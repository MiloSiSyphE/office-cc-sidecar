using System.Globalization;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;

// All coordinates are one based at the COM boundary, zero based inside the matrix.
internal sealed class ExcelGrid
{
    public readonly object?[,] Cells;
    public readonly HashSet<int> Percent = new();
    public readonly ExcelNumberFormat?[,] Formats;
    public int Rows => Cells.GetLength(0);
    public int Cols => Cells.GetLength(1);
    public string Address => Area(1, 1, Rows, Cols);
    private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
    private ExcelGrid(int rows, int cols)
    {
        CheckSize(rows, cols);
        Cells = new object?[rows, cols];
        Formats = new ExcelNumberFormat?[rows, cols];
    }
    public static void CheckSize(int rows, int cols)
    {
        if (rows is < 1 or > 5000 || cols is < 1 or > 200 || rows * cols > 50000)
            throw new ArgumentException("数据范围须在 5000 行、200 列、共 50000 格内。可先在 Excel 中精简数据或删除多余格式。");
    }
    public static string Col(int index)
    {
        if (index <= 0) throw new ArgumentOutOfRangeException(nameof(index));
        string name = "";
        for (; index > 0; index /= 26) name = (char)('A' + --index % 26) + name;
        return name;
    }
    public static (int Row, int Col) Start(JsonObject args)
    {
        if (args["start"] == null) return (1, 1);
        string start = args["start"]!.GetValue<string>().Trim().ToUpperInvariant();
        var match = Regex.Match(start, @"^\$?([A-Z]{1,3})\$?([1-9][0-9]{0,4})$");
        if (!match.Success) throw new ArgumentException("start 只接受单个起点，例如 B2。");
        int col = match.Groups[1].Value.Aggregate(0, (n, c) => n * 26 + c - 'A' + 1);
        int row = int.Parse(match.Groups[2].Value, Inv);
        CheckSize(row, col);
        return (row, col);
    }
    public static string Area(int row, int col, int nr, int nc)
    {
        CheckSize(checked(row + nr - 1), checked(col + nc - 1));
        return $"{Col(col)}{row}:{Col(col + nc - 1)}{row + nr - 1}";
    }
    public string Formula(string sheet) => $"='{sheet.Replace("'", "''")}'!$A$1:${Col(Cols)}${Rows}";
    public object?[][] Export() => Enumerable.Range(0, Rows).Select(r =>
        Enumerable.Range(0, Cols).Select(c => Cells[r, c]).ToArray()).ToArray();
    public static ExcelGrid FromRaw(object? raw, int nr, int nc)
    {
        var grid = new ExcelGrid(nr, nc);
        if (raw is Array a && a.Rank == 2)
        {
            if (a.GetLength(0) != nr || a.GetLength(1) != nc)
                throw new InvalidOperationException("Excel 返回的行列与请求不一致。");
            for (int r = 0; r < nr; r++)
                for (int c = 0; c < nc; c++)
                    grid.Cells[r, c] = a.GetValue(r + a.GetLowerBound(0), c + a.GetLowerBound(1));
        }
        else if (nr == 1 && nc == 1) grid.Cells[0, 0] = raw;
        else throw new InvalidOperationException("Excel 未返回二维数据。");
        // UsedRange can include stale formatting after a shrink.
        int endR = 1, endC = 1;
        for (int r = 0; r < nr; r++)
            for (int c = 0; c < nc; c++)
                if (grid.Cells[r, c] != null)
                {
                    endR = Math.Max(endR, r + 1);
                    endC = Math.Max(endC, c + 1);
                }
        if (endR == nr && endC == nc) return grid;
        var trimmed = new ExcelGrid(endR, endC);
        trimmed.Copy(grid, 1, 1);
        return trimmed;
    }
    private void Copy(ExcelGrid src, int row, int col)
    {
        for (int r = 0; r < Math.Min(src.Rows, Rows - row + 1); r++)
            for (int c = 0; c < Math.Min(src.Cols, Cols - col + 1); c++)
            {
                Cells[r + row - 1, c + col - 1] = src.Cells[r, c];
                if(src.Formats[r,c]!=null)Formats[r+row-1,c+col-1]=src.Formats[r,c];
            }
        foreach (int c in src.Percent) Percent.Add(c + col - 1);
    }
    public ExcelGrid Patch(ExcelGrid patch, int row, int col)
    {
        var grid = new ExcelGrid(Math.Max(Rows, row + patch.Rows - 1), Math.Max(Cols, col + patch.Cols - 1));
        grid.Copy(this, 1, 1);
        grid.Copy(patch, row, col);
        return grid;
    }
    public ExcelNumberFormat? NumberFormat(int r,int c)=>Cells[r,c] is double
        ?Formats[r,c]??(r>0&&Percent.Contains(c)?ExcelNumberFormat.Percent:null):null;

    public static ExcelGrid FromRows(object?[][] rows,ExcelNumberFormat?[][]? numberFormats=null)
    {
        var grid = new ExcelGrid(rows.Length, rows[0].Length);
        for (int r = 0; r < grid.Rows; r++)
            for (int c = 0; c < grid.Cols; c++)
            {
                grid.Cells[r, c] = rows[r][c];
                grid.Formats[r,c]=numberFormats?[r][c];
            }
        return grid;
    }

    public static ExcelGrid Parse(JsonObject args)
    {
        if (args["rows"] is not JsonArray list || list.Count == 0 || list[0] is not JsonArray first)
            throw new ArgumentException("请粘贴带表头的数据，或传入二维数组 rows。");
        var grid = new ExcelGrid(list.Count, first.Count);
        var (row, col) = Start(args);
        CheckSize(row + grid.Rows - 1, col + grid.Cols - 1);
        for (int r = 0; r < grid.Rows; r++)
        {
            if (list[r] is not JsonArray record || record.Count != grid.Cols)
                throw new ArgumentException($"第 {r + 1} 行列数与首行不一致，空格请填 null。");
            for (int c = 0; c < grid.Cols; c++)
            {
                var n = record[c];
                if (n == null) continue;
                if (n is not JsonValue v) throw new ArgumentException("每个单元格只接受文本、数字、布尔值或空值。");
                if (v.TryGetValue<string>(out string? s))
                {
                    if (s.Length > 32767 || s.Contains('\0')) throw new ArgumentException("单元格包含空字符或超过 32767 个字符。");
                    if (string.IsNullOrWhiteSpace(s)) continue;
                    if (r + row > 1 && c + col > 1 && Number(s, out double num, out bool percent))
                    {
                        grid.Cells[r, c] = num;
                        if (percent) grid.Percent.Add(c);
                    }
                    else grid.Cells[r, c] = s;
                }
                else if (v.TryGetValue<bool>(out bool boolean)) grid.Cells[r, c] = boolean;
                else if (double.TryParse(v.ToJsonString(), NumberStyles.Float, Inv, out double d) && double.IsFinite(d))
                    grid.Cells[r, c] = d;
                else throw new ArgumentException($"无法识别单元格 {Col(c + col)}{r + row}。");
            }
        }
        if(args["numberFormats"] is JsonArray formats){
            if(formats.Count!=grid.Rows)throw new ArgumentException("数字格式的行数与数据不一致。");
            for(int r=0;r<grid.Rows;r++){
                if(formats[r] is not JsonArray line||line.Count!=grid.Cols)
                    throw new ArgumentException("数字格式的列数与数据不一致。");
                for(int c=0;c<grid.Cols;c++){
                    if(line[c]==null)continue;
                    if(line[c] is not JsonObject item||item["id"] is not JsonValue idValue||
                        !idValue.TryGetValue<int>(out int id)||id is <0 or >65535)
                        throw new ArgumentException("Excel 数字格式编号无效。");
                    string? code=item["code"]?.GetValue<string>();
                    if(code is {Length:>1024}||code?.Contains('\0')==true||id>=164&&string.IsNullOrEmpty(code))
                        throw new ArgumentException("Excel 自定义数字格式无效。");
                    grid.Formats[r,c]=new ExcelNumberFormat(id,code);
                }
            }
        }
        if(args["percentColumns"] is JsonArray percentages)
            foreach(var column in percentages.Select(x=>x!.GetValue<int>()))
                if((uint)column<grid.Cols)grid.Percent.Add(column);
        return grid;
    }
    private static bool Number(string text, out double value, out bool percent)
    {
        string s = text.Trim();
        percent = s.EndsWith('%') || s.EndsWith('％');
        if (percent) s = s[..^1].TrimEnd();
        value = 0;
        if (s.Contains(',') && !Regex.IsMatch(s, @"^[+-]?[0-9]{1,3}(,[0-9]{3})+(\.[0-9]+)?$")) return false;
        if (!double.TryParse(s, NumberStyles.Float | NumberStyles.AllowThousands, Inv, out value) || !double.IsFinite(value)) return false;
        if (percent) value /= 100;
        return true;
    }
    public void ValidateChart(string kind)
    {
        if (Rows < 2 || Cols < 2) throw new ArgumentException("图表至少需两行两列，首行为表头，首列为分类。");
        if (kind is "pie" or "doughnut" && Cols != 2) throw new ArgumentException("饼图或圆环图请选择一列分类和一列数值。");
        if (kind == "combo" && Cols < 3) throw new ArgumentException("双轴组合图至少需要两个数值系列。");
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (int c = 1; c < Cols; c++)
        {
            var name = Convert.ToString(Cells[0, c], Inv)?.Trim();
            if (string.IsNullOrEmpty(name) || !names.Add(name))
                throw new ArgumentException($"请为 {Col(c + 1)}1 输入唯一系列名称。");
        }
        for (int r = 1; r < Rows; r++)
        {
            if (string.IsNullOrWhiteSpace(Convert.ToString(Cells[r, 0], Inv))) throw new ArgumentException($"A{r + 1} 缺少分类。");
            for (int c = kind == "scatter" ? 0 : 1; c < Cols; c++)
            {
                if (Cells[r, c] == null) continue;
                if (!Number(Convert.ToString(Cells[r, c], Inv) ?? "", out double num, out bool percent))
                    throw new ArgumentException($"{Col(c + 1)}{r + 1} 应为数值、百分比或空值。请粘贴值，不能执行公式。");
                Cells[r, c] = num;
                if (percent) Percent.Add(c);
            }
        }
    }
    // Assign Value2 once. Protect formula-like strings even in mixed OLE ranges.
    public object?[,] Payload()
    {
        var array = (object?[,])Cells.Clone();
        for (int r = 0; r < Rows; r++)
            for (int c = 0; c < Cols; c++)
                if (array[r, c] is string s && s.TrimStart() is {Length: > 0} t && t[0] is '=' or '+' or '-' or '@' or '\'')
                    array[r, c] = "'" + s;
        return array;
    }
}
