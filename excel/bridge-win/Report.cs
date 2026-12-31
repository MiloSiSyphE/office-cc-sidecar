using System.Globalization;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace ExcelLive;

internal static partial class ChartRules
{
    internal static string[]? Strings(JsonElement input, string key) => input.TryGetProperty(key, out var array)
        ? array.EnumerateArray().Select(v=>v.GetString()!).ToArray() : null;

    internal static void Validate(JsonElement input, bool verify)
    {
        string? Text(string key) => input.TryGetProperty(key, out var value) ? value.GetString() : null;
        var names = Strings(input, verify ? "expected_series" : "series_names");
        if (names != null && names.Distinct(StringComparer.OrdinalIgnoreCase).Count() != names.Length)
            throw new ArgumentException("Choose unique series names.");
        if (verify)
        {
            var (a,b) = Cell.Rectangle(Text("range")!);
            if ((long)(b.Row-a.Row+1)*(b.Col-a.Col+1) > 500)
                throw new ArgumentException("Limit report checks to 500 cells.");
            if (Text("chart_name") == null && (names != null || Text("chart_sheet") != null))
                throw new ArgumentException("Supply chart_name to verify a chart.");
            if (names != null) Source(Text("range"),null,"line",names.Length);
            return;
        }

        string? range = Text("source_range"), pivot = Text("pivot_name");
        string type = Text("chart_type")!;
        Source(range, pivot, type, names?.Length);
        var colors = Strings(input,"series_colors");
        if (pivot != null && (names != null || colors != null || input.TryGetProperty("line_width",out _)))
            throw new ArgumentException("Individual series options require a regular source_range.");
        if (colors != null)
        {
            if (VisualRules.SeriesLayer(TypeId(type)) == null) throw new ArgumentException("Do not flatten pie or doughnut slice colors.");
            var (a,b) = Cell.Rectangle(range!);
            if (colors.Length != (names?.Length ?? b.Col-a.Col))
                throw new ArgumentException("Supply one #RRGGBB per selected series.");
            foreach (string hex in colors) Cells.OleColor(hex);
        }
        if (input.TryGetProperty("line_width",out var width) &&
            (VisualRules.SeriesLayer(TypeId(type)) != "Line" || width.GetDouble() is < 0.25 or > 10))
            throw new ArgumentException("Use line_width from 0.25 to 10 for line charts.");
        if (type is "pie" or "doughnut" && (Text("axis_format") != null || Text("axis_title") != null || input.TryGetProperty("gridlines",out _)))
            throw new ArgumentException("This chart has no axes.");
        LiteralLabels(input, true);
    }

    internal static void LiteralLabels(JsonElement input, bool create)
    {
        foreach (var key in new[] {"title","chart_name","axis_title","axis_format","label_format"})
        {
            if (key == "chart_name" && !create) continue;
            if (input.TryGetProperty(key,out var field) && field.GetString() is string text &&
                (text.Length > (key == "chart_name" ? 128 : 255) || text.Any(char.IsControl) || text.TrimStart().StartsWith('=')))
                throw new ArgumentException($"Use short literal text for {key}.");
        }
    }

    internal static int[] Columns(int firstCol, object?[] headers, string[]? requested)
    {
        if (requested == null) return Enumerable.Range(firstCol+1, headers.Length-1).ToArray();
        var columns = new List<int>();
        foreach (var name in requested)
        {
            var matches = Enumerable.Range(1,headers.Length-1)
                .Where(i=>string.Equals(Convert.ToString(headers[i],CultureInfo.InvariantCulture),name,StringComparison.OrdinalIgnoreCase)).ToArray();
            if (matches.Length != 1) throw new ArgumentException($"Expected one matching value-column header for {name}, found {matches.Length}.");
            columns.Add(firstCol + matches[0]);
        }
        return columns.ToArray();
    }

    // Match all three SERIES arguments, with or without local workbook
    // qualification. Never use a substring match that confuses D with AD.
    internal static bool Bound(string formula, string book, string sheet, Cell first, Cell last, int col, int index)
    {
        string Prefix(string name) => "(?:" + Regex.Escape(name) + "|'" + Regex.Escape(name.Replace("'","''")) + "')";
        var prefix = "(?:" + Prefix(sheet) + "|" + Prefix($"[{book}]{sheet}") + ")!";
        string A1(int row,int column) => @"\$?" + Cell.Column(column) + @"\$?" + row.ToString(CultureInfo.InvariantCulture);
        string Span(int column)
        {
            string a = A1(first.Row+1,column), b = A1(last.Row,column);
            return prefix+a+(a==b ? "(?::"+b+")?" : ":"+b);
        }
        string source = prefix + A1(first.Row,col) + "," + Span(first.Col) + "," + Span(col);
        return Regex.IsMatch(formula, @"\A=SERIES\(" + source + "," + index + @"\)\z",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));
    }
}

internal sealed partial class ExcelComClient
{
    static int[] ChartColumns(Com source, Cell first, Cell last, string[]? names)
    {
        var row = source.Range($"{first}:{new Cell(first.Row,last.Col)}").Get("Value2");
        return ChartRules.Columns(first.Col,Cells.Matrix(row,1,last.Col-first.Col+1)[0],names);
    }

    void CheckSeries(Com collection, string sourceName, Cell first, Cell last, int[] columns)
    {
        if (collection.Int("Count") != columns.Length)
            throw new InvalidOperationException($"Expected {columns.Length} chart series, found {collection.Int("Count")}.");
        var workbook = Workbook;
        for (int i=0;i<columns.Length;i++)
        {
            using var lease = scope.Batch();
            var series = collection.Item(i+1);
            if (series.Object("Points").Int("Count") != last.Row-first.Row)
                throw new InvalidOperationException($"Series {i+1} has an unexpected point count. Check filters or hidden rows.");
            if (!ChartRules.Bound(series.Text("Formula"),workbook,sourceName,first,last,columns[i],i+1))
                throw new InvalidOperationException($"Series {i+1} does not match the expected header, categories and source column {Cell.Column(columns[i])}.");
        }
    }

    object VerifyReport()
    {
        var source = Sheet(Arg("sheet"));
        var (first,last) = Cell.Rectangle(Arg("range"));
        int rows = last.Row-first.Row+1, cols = last.Col-first.Col+1;
        var area = source.Range(Arg("range"));
        var raw = area.Get("Value2");
        var formulas = area.Get("HasFormula") is false ? null : area.Get("Formula");
        var values = Cells.Matrix(raw,rows,cols);
        int formulaCount = 0;
        var errors = new List<string>();
        var samples = new List<object>();
        var expected = ChartRules.Strings(args,"formula_columns");
        if (expected != null)
        {
            if (rows < 2) throw new ArgumentException("Supply headers and data rows for formula_columns.");
            foreach (var col in ChartRules.Columns(first.Col,values[0],expected))
            {
                string address = $"{new Cell(first.Row+1,col)}:{new Cell(last.Row,col)}";
                if (source.Range(address).Get("HasFormula") is not true)
                    errors.Add($"{address} contains blank or hard-coded cells. Expected formulas in every row.");
            }
        }
        for (int r=0;r<rows;r++)
        for (int c=0;c<cols;c++)
        {
            string address = new Cell(first.Row+r,first.Col+c).ToString();
            if (Cells.Error(Cells.At(raw,r,c)) is string error) errors.Add($"{address} {error}");
            if (formulas == null || Cells.At(formulas,r,c) is not string formula || !formula.StartsWith('=')) continue;
            formulaCount++;
            if (samples.Count < 12) samples.Add(new {address,formula=Clip(formula,360)});
            if (QuotedText.Replace(formula,"").Contains("#REF!",StringComparison.OrdinalIgnoreCase))
                errors.Add($"{address} broken formula reference");
        }
        bool? chartVerified = null;
        object? chart = null;
        if (Opt("chart_name") is string name)
        {
            var host = Opt("chart_sheet") is string tab ? Sheet(tab) : source;
            var frame = NamedChart(host,name);
            chart = DescribeChart(frame);
            if (ChartRules.Strings(args,"expected_series") is { } names)
            {
                chartVerified = false;
                try
                {
                    var columns = ChartRules.Columns(first.Col,values[0],names);
                    CheckSeries(frame.Object("Chart").Object("SeriesCollection"),source.Text("Name"),first,last,columns);
                    chartVerified = true;
                }
                catch (Exception e) when (e is ArgumentException or InvalidOperationException) { errors.Add(e.Message); }
            }
        }
        bool calculationPending = app.Int("CalculationState") != 0;
        if (calculationPending) errors.Add("Excel calculation is pending. Recheck after calculation finishes.");
        return new { workbook = Workbook, sheet = source.Text("Name"), range = area.Address(),
            ok = errors.Count == 0, errors, values, formulaCount, formulaSamples = samples, chart, chartVerified, calculationPending };
    }
}
