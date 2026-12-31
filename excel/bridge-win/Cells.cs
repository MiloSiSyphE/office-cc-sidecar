using System.Globalization;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace ExcelLive;

internal readonly record struct Cell(int Row, int Col)
{
    public static Cell Parse(string address)
    {
        var m = Regex.Match(address, @"^\$?([A-Za-z]{1,3})\$?([1-9]\d{0,6})\z");
        if (!m.Success) throw new ArgumentException($"Expected one A1 cell, received {address}.");
        int col = 0;
        foreach (var c in m.Groups[1].Value.ToUpperInvariant()) col = col * 26 + (c - 'A' + 1);
        var cell = new Cell(int.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture), col);
        cell.Check();
        return cell;
    }

    public static (Cell Start, Cell End) Rectangle(string range)
    {
        string[] ends = range.Split(':');
        if (ends.Length > 2) throw new ArgumentException("Expected a single A1 rectangle.");
        var first = Parse(ends[0]);
        var last = Parse(ends[^1]);
        if (first.Row > last.Row || first.Col > last.Col) throw new ArgumentException("Expected top-left:bottom-right.");
        return (first, last);
    }

    public static string Column(int col)
    {
        string result = "";
        for (; col > 0; col /= 26)
        {
            col--;
            result = (char)('A' + col % 26) + result;
        }
        return result;
    }

    public void Check()
    {
        if (Row is < 1 or > 1048576 || Col is < 1 or > 16384)
            throw new ArgumentOutOfRangeException(nameof(Cell), "Range exceeds Excel limits.");
    }

    public override string ToString() => Column(Col) + Row.ToString(CultureInfo.InvariantCulture);
}

internal static class Cells
{
    public static object? Scalar(JsonElement elem) => elem.ValueKind switch
    {
        JsonValueKind.Number => elem.GetDouble(),
        JsonValueKind.String => elem.GetString(),
        JsonValueKind.True => true, JsonValueKind.False => false, JsonValueKind.Null => null,
        _ => throw new ArgumentException("Expected a scalar value.")
    };

    public static string? Error(object? value)
    {
        int n = value switch { ErrorWrapper w => w.ErrorCode, int i when (i & 0xFFFF0000) == 0x800A0000 => i, _ => 0 };
        return (n & 0xFFFF) switch
        {
            2000 => "#NULL!", 2007 => "#DIV/0!", 2015 => "#VALUE!", 2023 => "#REF!",
            2029 => "#NAME?", 2036 => "#NUM!", 2042 => "#N/A", 2043 => "#GETTING_DATA",
            2045 => "#SPILL!", 2046 => "#CONNECT!", 2047 => "#BLOCKED!", 2048 => "#UNKNOWN!",
            2049 => "#FIELD!", 2050 => "#CALC!", _ => n == 0 ? null : $"#ERROR({n & 0xFFFF})"
        };
    }

    // Excel returns a scalar for one cell and a 1-based SAFEARRAY for rectangles.
    public static object? At(object? data, int row, int col)
    {
        if (data is Array a && a.Rank == 2)
            return a.GetValue(row + a.GetLowerBound(0), col + a.GetLowerBound(1));
        if (row != 0 || col != 0) throw new InvalidOperationException("Excel returned fewer cells than expected.");
        return data;
    }

    public static object?[][] Matrix(object? data, int rows, int cols)
    {
        var output = new object?[rows][];
        for (int r = 0; r < rows; r++)
        {
            output[r] = new object?[cols];
            for (int c = 0; c < cols; c++)
            {
                var value = At(data, r, c);
                output[r][c] = Error(value) ?? value;
            }
        }
        return output;
    }

    public static string HexColor(int color) => $"#{color & 255:X2}{color >> 8 & 255:X2}{color >> 16 & 255:X2}";

    public static int OleColor(string hex)
    {
        if (!Regex.IsMatch(hex, @"^#[0-9A-Fa-f]{6}\z")) throw new ArgumentException("Expected #RRGGBB.");
        int n = int.Parse(hex.AsSpan(1), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
        return (n & 0xFF) << 16 | (n & 0xFF00) | (n >> 16);
    }

    public static object?[,] Input(JsonElement matrix, bool formula)
    {
        int rows = matrix.GetArrayLength(), cols = matrix[0].GetArrayLength();
        if ((long)rows * cols > 10000) throw new ArgumentException("Split writes into blocks of up to 10,000 cells.");
        var output = new object?[rows, cols];
        int r = 0;
        foreach (var row in matrix.EnumerateArray())
        {
            int c = 0;
            foreach (var cell in row.EnumerateArray())
            {
                var value = Scalar(cell);
                // Prevent an untrusted literal from silently becoming a formula.
                if (!formula && value is string { Length: > 0 } s && s.TrimStart() is { Length: > 0 } trimmed &&
                    trimmed[0] is '=' or '+' or '-' or '@' or '\'')
                    value = "'" + s;
                output[r, c++] = value;
            }
            r++;
        }
        return output;
    }
}
