using System.Globalization;
using System.Text.RegularExpressions;

namespace ExcelLive;

internal sealed partial class ExcelComClient
{
    // UsedRange can include millions of formatted empty cells. Subdivide by
    // row, pruning empty slabs before marshalling 2-D arrays across COM.
    void Scan(Com sheet, Com used, bool values, Action<Cell, string?, object?> visit)
    {
        int top = used.Int("Row"), left = used.Int("Column");
        int height = used.Object("Rows").Int("Count"), width = used.Object("Columns").Int("Count");
        // Excel returns False for an entirely literal range and Null for a
        // mixed range. Read the Formula matrix only when it can add data.
        bool hasFormulas = used.Get("HasFormula") is not false;
        if (!hasFormulas && !values) return;
        var functions = app.Object("WorksheetFunction");
        void Block(int row, int rows)
        {
            using var batch = scope.Batch();
            var area = sheet.Range($"{new Cell(row, left)}:{new Cell(row + rows - 1, left + width - 1)}");
            if ((long)rows * width > 32768)
            {
                if (Convert.ToDouble(functions.Call("CountA", area.Raw)) == 0) return;
                int half = rows / 2;
                Block(row, half);
                Block(row + half, rows - half);
                return;
            }
            var formulas = hasFormulas ? area.Get("Formula") : null;
            var data = values ? area.Get("Value2") : null;
            for (int r = 0; r < rows; r++)
            for (int c = 0; c < width; c++)
            {
                string? formula = formulas == null ? null : Cells.At(formulas, r, c) as string;
                if (formula?.StartsWith('=') != true) formula = null;
                var value = values ? Cells.At(data, r, c) : null;
                if (formula != null || value != null) visit(new Cell(row + r, left + c), formula, value);
            }
        }
        Block(top, height);
    }

    // Formula references include apostrophe escapes, Unicode names, and 3-D
    // references. Ignore quoted strings and avoid guessing INDIRECT targets.
    static readonly Regex QuotedText = new(@"""(?:""""|[^""])*""", RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));
    static readonly Regex Reference = new(@"(?:'(?<sheet>(?:[^']|'')+)'|(?<sheet>(?:\[[^\]]+\])?[\p{L}\p{M}\p{N}_.:]+))!",
        RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));

    internal static IEnumerable<string> Dependencies(string formula)
    {
        var expression = QuotedText.Replace(formula, " ");
        foreach (Match match in Reference.Matches(expression))
        {
            string source = match.Groups["sheet"].Value.Replace("''", "'");
            if (source != "REF" || match.Index == 0 || expression[match.Index - 1] != '#') yield return source;
        }
    }

    List<object> Enumerate(Com collection, Func<Com, object> project)
    {
        var items = new List<object>();
        int count = collection.Int("Count");
        for (int i = 1; i <= count; i++)
        {
            using var batch = scope.Batch();
            items.Add(project(collection.Item(i)));
        }
        return items;
    }

    object Inspect()
    {
        var names = Enumerate(book.Object("Names"), n => new { name = n.Text("Name"), refersTo = n.Text("RefersTo") });
        var sheets = Enumerate(book.Object("Sheets"), sheet =>
        {
            string name = sheet.Text("Name");
            int type = sheet.Int("Type");
            int visible = sheet.Int("Visible");
            if (type != -4167) return new { name, type, visible }; // chart, dialog or macro sheet
            var used = sheet.Object("UsedRange");
            var tables = Enumerate(sheet.Object("ListObjects"), t =>
                new { name = t.Text("Name"), range = t.Object("Range").Address() });
            var pivots = Enumerate(sheet.Object("PivotTables"), p =>
                new { name = p.Text("Name"), range = p.Object("TableRange2").Address() });
            var edges = new Dictionary<string, (long Count, string Example)>(StringComparer.OrdinalIgnoreCase);
            long formulaCount = 0;
            Scan(sheet, used, false, (cell, formula, _) =>
            {
                formulaCount++;
                foreach (string source in Dependencies(formula!).Distinct(StringComparer.OrdinalIgnoreCase))
                {
                    if (name.Equals(source, StringComparison.OrdinalIgnoreCase)) continue;
                    edges[source] = edges.TryGetValue(source, out var e) ? (e.Count + 1, e.Example) : (1, cell.ToString());
                }
            });
            return new
            {
                name, type, visible, usedRange = used.Address(), rows = used.Object("Rows").Int("Count"),
                cols = used.Object("Columns").Int("Count"), tables, pivots, formulaCount,
                dependencies = edges.Select(e => new { from = e.Key, to = name, formulas = e.Value.Count, example = e.Value.Example }).ToArray()
            };
        });
        return new { workbook = Workbook, sheets, names, coverage = "Explicit sheet references in worksheet formulas. INDIRECT and dynamic named references are not resolved." };
    }

    // A number between formulas is evidence, not proof, of a hard-coded
    // overwrite. Retain just the latest cells in each column while scanning.
    sealed class History
    {
        public int LastRow;
        public bool LastFormula, LastNumber, PreviousFormula;
        public object? LastValue;
    }

    object Diagnose(Action<string>? progress=null, List<DiagnosisFailure>? failures=null)
    {
        int offset = args.TryGetProperty("offset", out var pos) ? pos.GetInt32() : 0;
        const int limit = 500;
        long total = 0;
        long formulaCount = 0;
        var findings = new List<object>();
        var visibility = new List<VisibilityResult>();
        var counts = new Dictionary<string, long>();
        var scanned = new List<string>();
        var issues = new List<string>();
        failures ??= [];
        var links = new List<object>();
        void Report(string kind, string? sheet, string address, object? detail = null)
        {
            counts[kind] = counts.GetValueOrDefault(kind) + 1;
            if (total++ >= offset && findings.Count < limit) findings.Add(new { kind, sheet, address, detail });
        }
        void Attempt(string label, Action action, string sheet = "工作簿")
        {
            try { action(); }
            catch (Exception e)
            {
                var failure = DiagnosisFailure.From(label,sheet,e);
                failures.Add(failure);
                issues.Add($"{sheet} · {label}: {failure.Reason}");
            }
        }
        void Check(Com sheet)
        {
            string name = sheet.Text("Name");
            progress?.Invoke(name);
            Attempt("单元格和公式扫描", () => ScanSheet(sheet,name),name);
        }
        void ScanSheet(Com sheet, string name)
        {
            var used = sheet.Object("UsedRange");
            if (progress != null && (long)used.Object("Rows").Int("Count") * used.Object("Columns").Int("Count") > 3000000)
                throw new InvalidOperationException("自动诊断最多扫描 300 万格，请指定工作表运行 diagnose_workbook。");
            void InspectVisibility(bool rows)
            {
                var detail=Hidden(sheet,used,name,rows,a=>Report(rows?"hidden_rows":"hidden_columns",name,a));
                visibility.Add(detail);
                if (detail.Failure() is { } failure)
                {
                    failures.Add(failure);
                    issues.Add($"{name} · {failure.Item}: {failure.Reason}");
                }
            }
            Attempt("隐藏行",()=>InspectVisibility(true),name);
            Attempt("隐藏列",()=>InspectVisibility(false),name);
            long before = formulaCount;
            var stats = new Dictionary<int, History>();
            Scan(sheet, used, true, (cell, formula, value) =>
            {
                if (formula!=null) formulaCount++;
                if (Cells.Error(value) is string error)
                    Report("cell_error", name, cell.ToString(), new { error, formula });
                if (formula != null && QuotedText.Replace(formula, "").Contains("#REF!", StringComparison.OrdinalIgnoreCase))
                    Report("broken_reference", name, cell.ToString(), formula);
                if (formula == null && value is string text)
                {
                    if (text.Trim() != text) Report("extra_whitespace", name, cell.ToString());
                    if (double.TryParse(text, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out _))
                        Report("number_as_text", name, cell.ToString());
                }
                if (!stats.TryGetValue(cell.Col, out var h)) stats[cell.Col] = h = new();
                bool isNumber = value is double or decimal or long or short || value is int && Cells.Error(value) == null;
                if (cell.Row - h.LastRow == 1 && h.PreviousFormula && !h.LastFormula && h.LastNumber && formula != null)
                    Report("possible_hardcoded_override", name, new Cell(h.LastRow, cell.Col).ToString(), h.LastValue);
                if (cell.Row - h.LastRow == 2 && (h.LastNumber && isNumber || h.LastFormula && formula != null))
                    Report("possible_blank", name, new Cell(cell.Row - 1, cell.Col).ToString());
                h.PreviousFormula = cell.Row - h.LastRow == 1 && h.LastFormula;
                h.LastFormula = formula != null;
                h.LastValue = value;
                h.LastNumber = isNumber;
                h.LastRow = cell.Row;
            });
            // A formula-free sheet cannot contain a cell formula cycle.
            // Skip the optional CircularReference probe on raw data imports.
            if (formulaCount > before) Attempt("循环引用", () =>
            {
                if (sheet.Maybe("CircularReference") is { } circle)
                    Report("circular_reference", name, circle.Address(), circle.Text("Formula"));
            },name);
            scanned.Add(name);
        }

        if (Opt("sheet") is string only) Check(Sheet(only));
        else
        {
            var sheets = book.Object("Worksheets");
            int count = sheets.Int("Count");
            for (int i = 1; i <= count; i++)
            {
                using var batch = scope.Batch();
                Attempt("工作表访问", () => Check(sheets.Item(i)), $"第 {i} 张工作表");
            }
        }
        Attempt("定义名称", () =>
        {
            var names = book.Object("Names");
            int count = names.Int("Count");
            for (int i = 1; i <= count; i++)
            {
                using var batch = scope.Batch();
                var n = names.Item(i);
                string refers = n.Text("RefersTo");
                if (refers.Contains("#REF!", StringComparison.OrdinalIgnoreCase)) Report("broken_name", null, n.Text("Name"), refers);
            }
        });
        Attempt("外部链接清单", () =>
        {
            if (book.Call("LinkSources", 1) is not Array sources) return;
            if (progress!=null)
            {
                // During automatic import never probe linked file locations.
                Report("external_links_present",null,"",sources.Length);
                return;
            }
            foreach (string path in sources)
                Attempt($"LinkInfo {path}", () =>
                {
                    int status = Convert.ToInt32(book.Call("LinkInfo", path, 3, 1));
                    links.Add(new { path, status });
                    if (status is 1 or 2 or 7) Report("broken_external_link", null, path, status);
                    else if (status is not (0 or 9)) Report("review_external_link", null, path, status);
                });
        });
        return new
        {
            workbook = Workbook, scanned, issues, failures, visibility, links, counts, total, findings, formulaCount,
            nextOffset = total > offset + findings.Count ? (long?)offset + findings.Count : null,
            coverage = "Used ranges. Excel reports the first circular reference per worksheet. Overwrites, numeric text and gaps are heuristics. LinkInfo queries only, no link updates."
        };
    }
}
