using System.Text.RegularExpressions;
using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Excel;

/// <summary>1-based cell reference in A1 notation.</summary>
public readonly partial record struct CellRef(int Row, int Column)
{
    public const int MaxRow = 1_048_576;
    public const int MaxColumn = 16_384; // XFD

    public string Address => $"{ColumnName(Column)}{Row}";

    [GeneratedRegex(@"^\$?([A-Za-z]{1,3})\$?([1-9][0-9]{0,6})$", RegexOptions.CultureInvariant)]
    private static partial Regex CellPattern();

    public static CellRef Parse(string text)
    {
        var match = CellPattern().Match(text?.Trim() ?? "");
        if (!match.Success)
        {
            throw OfficeMcpException.InvalidRange(text ?? "", "ожидается ссылка вида A1 или $B$2");
        }

        var column = 0;
        foreach (var ch in match.Groups[1].Value.ToUpperInvariant())
        {
            column = column * 26 + (ch - 'A' + 1);
        }

        var row = int.Parse(match.Groups[2].Value);
        if (row > MaxRow || column > MaxColumn)
        {
            throw OfficeMcpException.InvalidRange(text!, "ссылка за пределами листа Excel");
        }

        return new CellRef(row, column);
    }

    public static bool TryParse(string text, out CellRef result)
    {
        try
        {
            result = Parse(text);
            return true;
        }
        catch (OfficeMcpException)
        {
            result = default;
            return false;
        }
    }

    [GeneratedRegex(@"^\$?([A-Za-z]{1,3})$", RegexOptions.CultureInvariant)]
    private static partial Regex ColumnPattern();

    /// <summary>Parses a column letter ('A'..'XFD', optional '$') into a 1-based column index.</summary>
    public static int ParseColumn(string text)
    {
        var match = ColumnPattern().Match(text?.Trim() ?? "");
        if (!match.Success)
        {
            throw OfficeMcpException.InvalidRange(text ?? "", "ожидается буква столбца, например 'B'");
        }

        var column = 0;
        foreach (var ch in match.Groups[1].Value.ToUpperInvariant())
        {
            column = column * 26 + (ch - 'A' + 1);
        }

        if (column > MaxColumn)
        {
            throw OfficeMcpException.InvalidRange(text!, "столбец за пределами листа Excel");
        }

        return column;
    }

    public static string ColumnName(int column)
    {
        if (column is < 1 or > MaxColumn)
        {
            throw OfficeMcpException.InvalidRange(column.ToString(), "номер столбца за пределами листа Excel");
        }

        Span<char> buffer = stackalloc char[3];
        var length = 0;
        while (column > 0)
        {
            column--;
            buffer[length++] = (char)('A' + column % 26);
            column /= 26;
        }

        Span<char> result = stackalloc char[length];
        for (var i = 0; i < length; i++)
        {
            result[i] = buffer[length - 1 - i];
        }

        return new string(result);
    }
}

/// <summary>Rectangular A1 range ("A1", "B2:D5"); always normalized so Start is the top-left cell.</summary>
public readonly record struct RangeRef(CellRef Start, CellRef End)
{
    public int RowCount => End.Row - Start.Row + 1;
    public int ColumnCount => End.Column - Start.Column + 1;

    public string Address => Start == End ? Start.Address : $"{Start.Address}:{End.Address}";

    public static RangeRef Parse(string text)
    {
        var parts = (text ?? "").Split(':', 2);
        var first = CellRef.Parse(parts[0]);
        var second = parts.Length == 2 ? CellRef.Parse(parts[1]) : first;
        return new RangeRef(
            new CellRef(Math.Min(first.Row, second.Row), Math.Min(first.Column, second.Column)),
            new CellRef(Math.Max(first.Row, second.Row), Math.Max(first.Column, second.Column)));
    }

    public static RangeRef FromDimensions(CellRef start, int rowCount, int columnCount)
    {
        if (rowCount < 1 || columnCount < 1)
        {
            throw OfficeMcpException.InvalidRange(start.Address, "пустой диапазон");
        }

        var endRow = (long)start.Row + rowCount - 1;
        var endColumn = (long)start.Column + columnCount - 1;
        if (endRow > CellRef.MaxRow || endColumn > CellRef.MaxColumn)
        {
            throw OfficeMcpException.InvalidRange(start.Address, "диапазон за пределами листа Excel");
        }

        return new RangeRef(start, new CellRef((int)endRow, (int)endColumn));
    }
}
