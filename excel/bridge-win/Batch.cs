using System.Text.Json;
using System.Text.RegularExpressions;

namespace ExcelLive;

internal static class BatchRules
{
    internal const int MaxItems = 32;
    internal static Tool Item(string type)
    {
        var tool = Tool.All.Single(t => t.Name == (type == "blocks" ? "write_range" : "format_range"));
        var fields = tool.Fields[1..]; // Nested items cannot override the outer sheet.
        if (type == "formats") fields = [..fields,
            new("highlight_above","Add a greater-than conditional fill rule with this numeric threshold. Existing rules are kept.", "number",true),
            new("highlight_color","Conditional fill color #RRGGBB, required with highlight_above.",Optional:true)];
        return tool with { Fields = fields };
    }

    internal static (Cell Start, Cell End) Bounds(JsonElement item, bool write)
    {
        if (!write) return Cell.Rectangle(item.GetProperty("range").GetString()!);
        Cell start = Cell.Parse(item.GetProperty("start_cell").GetString()!);
        var rows = item.GetProperty("values");
        var end = new Cell(start.Row + rows.GetArrayLength() - 1, start.Col + rows[0].GetArrayLength() - 1);
        end.Check();
        return (start, end);
    }

    internal static string Area(JsonElement args, bool write)
    {
        var areas = args.GetProperty(write ? "blocks" : "formats").EnumerateArray().Select(i => Bounds(i, write)).ToArray();
        var start = new Cell(areas.Min(a => a.Start.Row), areas.Min(a => a.Start.Col));
        var end = new Cell(areas.Max(a => a.End.Row), areas.Max(a => a.End.Col));
        return start == end ? start.ToString() : $"{start}:{end}";
    }

    internal static bool IsFormula(JsonElement item) => item.TryGetProperty("is_formula", out var flag) && flag.GetBoolean();

    internal static HashSet<string> Validate(JsonElement args, bool write)
    {
        long total = 0;
        var sheets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var targets = new List<(Cell Start, Cell End)>();
        foreach (var item in args.GetProperty(write ? "blocks" : "formats").EnumerateArray())
        {
            var (a,b) = Bounds(item, write);
            total += (long)(b.Row - a.Row + 1) * (b.Col - a.Col + 1);
            if (total > (write ? 10000 : 50000))
                throw new ArgumentException(write ? "Write at most 10,000 cells per batch." : "Format at most 50,000 cells per batch.");
            if (!write) continue;
            if (targets.Any(p => p.Start.Row <= b.Row && p.End.Row >= a.Row && p.Start.Col <= b.Col && p.End.Col >= a.Col))
                throw new ArgumentException($"Overlapping write at {a}:{b}.");
            targets.Add((a,b));
            if (!IsFormula(item)) continue;
            foreach (var row in item.GetProperty("values").EnumerateArray())
            foreach (var value in row.EnumerateArray())
            {
                if (value.ValueKind != JsonValueKind.String)
                    throw new ArgumentException("Keep literals and formulas in separate blocks.");
                Formula(value.GetString()!, sheets);
            }
        }
        return sheets;
    }

    // Batch writes are eligible for unattended use. Accept only a small local
    // expression language, not arbitrary Excel names, UDFs, DDE, linked files,
    // structured references, dynamic indirection or network-capable functions.
    static readonly HashSet<string> Functions = new((
        "ABS AND AVERAGE AVERAGEIF AVERAGEIFS CEILING CHOOSE CLEAN COLUMN COLUMNS CONCATENATE COUNT COUNTA COUNTBLANK COUNTIF COUNTIFS " +
        "DATE DATEVALUE DAY DAYS EDATE EOMONTH EXACT FIND FLOOR HLOOKUP HOUR IF IFERROR IFNA IFS INDEX INT ISBLANK ISERROR ISNUMBER " +
        "ISOWEEKNUM ISTEXT LARGE LEFT LEN LOOKUP LOWER MATCH MAX MAXIFS MEDIAN MID MIN MINIFS MINUTE MOD MONTH N NOT OR PERCENTILE " +
        "PRODUCT RANK REPLACE RIGHT ROUND ROUNDDOWN ROUNDUP ROW ROWS SEARCH SECOND SMALL STDEV STDEVP SUBSTITUTE SUBTOTAL SUM SUMIF " +
        "SUMIFS SUMPRODUCT TEXT TIME TODAY TRIM UPPER VALUE VLOOKUP WEEKDAY WEEKNUM XLOOKUP YEAR").Split(' '), StringComparer.OrdinalIgnoreCase);
    static readonly Regex Token = new("""
        \G(?:"(?:""|[^"])*"|(?:(?<sheet>'(?:[^'\\/:*?\[\]|]|'')+'|[\p{L}\p{N}_.]+)!)?(?:(?<cell>\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6})|(?<cols>\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}))|(?<word>[a-zA-Z]+)|[0-9]+(?:\.[0-9]+)?(?:[Ee][+-]?[0-9]+)?|[ +*/<>=%,():&^.-])
        """, RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));

    internal static void Formula(string formula, HashSet<string> sheets)
    {
        const string error = "Use a local = formula with supported built-in functions and A1 references only.";
        if (formula.Length is < 2 or > 8192 || formula[0] != '=' || formula.Any(char.IsControl))
            throw new ArgumentException(error);
        int depth = 0;
        for (int i = 1; i < formula.Length;)
        {
            var token = Token.Match(formula, i);
            if (!token.Success) throw new ArgumentException(error);
            if (token.Groups["sheet"].Success)
            {
                string sheet = token.Groups["sheet"].Value;
                if (sheet.StartsWith('\'')) sheet = sheet[1..^1].Replace("''","'");
                if (sheet.Length > 31) throw new ArgumentException(error);
                sheets.Add(sheet);
            }
            if (token.Groups["cell"].Success) Cell.Parse(token.Groups["cell"].Value);
            if (token.Groups["cols"].Success)
                foreach (string column in token.Groups["cols"].Value.Split(':')) Cell.Parse(column + "1");
            i += token.Length;
            if (token.Groups["word"].Success)
            {
                string word = token.Value;
                if (i < formula.Length && formula[i] == '(' && Functions.Contains(word))
                {
                    i++;
                    depth++;
                }
                else if (!word.Equals("TRUE",StringComparison.OrdinalIgnoreCase) && !word.Equals("FALSE",StringComparison.OrdinalIgnoreCase))
                    throw new ArgumentException(error);
            }
            else if (token.Value == "(")
            {
                int pos = token.Index - 1;
                while (pos > 0 && formula[pos] == ' ') pos--;
                if (!"=+-*/^&<>,(".Contains(formula[pos])) throw new ArgumentException(error);
                depth++;
            }
            else if (token.Value == ")" && --depth < 0) throw new ArgumentException(error);
        }
        if (depth != 0) throw new ArgumentException(error);
    }
}

internal sealed partial class ExcelComClient
{
    object BatchWrite()
    {
        var target = Sheet(Arg("sheet"));
        foreach (var sheet in BatchRules.Validate(args, true))
            if (!VisualSame(Sheet(sheet).Text("Name"), sheet)) throw new ArgumentException("Unresolved local worksheet.");
        // A blank table cell can belong to a calculated column. A normal
        // Excel edit there may fill other rows outside the requested area.
        var tables = target.Object("ListObjects");
        int count = tables.Int("Count");
        var tableAreas = new List<(Cell Start, Cell End)>();
        for (int i = 1; i <= count; i++)
        {
            using var lease = scope.Batch();
            tableAreas.Add(Cell.Rectangle(tables.Item(i).Object("Range").Address()));
        }
        var functions = app.Object("WorksheetFunction");
        var pending = new List<(Com Range, string Address, bool Formula, object?[,] Matrix)>();
        void RequireEmpty(Com area, string address)
        {
            if (area.Get("MergeCells") is not false || area.Get("HasArray") is not false ||
                Convert.ToDouble(functions.Call("CountA",area.Raw)) != 0)
                throw new InvalidOperationException($"批量写入只允许未合并的空白区域。请检查 {address}。");
        }
        foreach (var block in args.GetProperty("blocks").EnumerateArray())
        {
            var (start,end) = BatchRules.Bounds(block, true);
            string address = $"{start}:{end}";
            if (tableAreas.Any(p => p.Start.Row <= end.Row && p.End.Row >= start.Row &&
                p.Start.Col <= end.Col && p.End.Col >= start.Col))
                throw new InvalidOperationException($"批量写入区域 {address} 与现有表格重叠，请选择表格以外的空白区域。");
            var area = target.Range(address);
            RequireEmpty(area,address);
            bool formula = BatchRules.IsFormula(block);
            pending.Add((area,address,formula,Cells.Input(block.GetProperty("values"), formula)));
        }
        foreach (var item in pending)
        {
            // A table, another formula or a concurrent edit can populate later
            // cells after preflight. Never overwrite such a change.
            RequireEmpty(item.Range,item.Address);
            item.Range.Set(item.Formula ? "Formula" : "Value2", item.Matrix.Length == 1 ? item.Matrix[0,0] : item.Matrix);
        }
        return new { workbook = Workbook, sheet = Arg("sheet"), cells = pending.Sum(p => p.Matrix.Length),
            blocks = pending.Select(p => new { range = p.Address, formula = p.Formula }).ToArray() };
    }

    object BatchFormat(TurnJournal? turn,Action ready)
    {
        var target = Sheet(Arg("sheet"));
        bool protect=turn?.IsDelivered(Arg("sheet"),()=>SheetStamp(target))==true;
        var preserved=new List<string>();
        var pending = new List<(Com Range, string Address, RangeStyle Style)>();
        foreach (var patch in args.GetProperty("formats").EnumerateArray())
        {
            var style = new RangeStyle(patch);
            var address = patch.GetProperty("range").GetString()!;
            var range = target.Range(address);
            if(TurnJournal.KeepCardFormat(protect,address,style))preserved.Add(address);
            ValidateFit(range,style);
            pending.Add((range,address,style));
        }
        for(int i=0;i<pending.Count;i++){
            var item=pending[i];
            try { ready(); ApplyStyle(item.Range,item.Style); }
            catch(Exception ex) {
                throw new InvalidOperationException($"批量格式未完成。已完成 {i} 项，第 {i+1} 项 {item.Address} 需核查，后续 {pending.Count-i-1} 项未执行。"+ex.Message,ex);
            }
        }
        if(preserved.Count>0)return new {workbook=Workbook,sheet=Arg("sheet"),
            processed=pending.Select(p=>p.Address).ToArray(), numberFormatPreserved=preserved,note=TurnJournal.FormatNote};
        return new { workbook = Workbook, sheet = Arg("sheet"), formatted = pending.Select(p => p.Address).ToArray() };
    }
}
