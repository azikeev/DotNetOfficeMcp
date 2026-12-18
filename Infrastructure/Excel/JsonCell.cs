using System.Text.Json;
using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Excel;

/// <summary>
/// Converts JSON cell values (number, string, boolean, null) to CLR values.
/// Strings starting with '=' are treated as formulas by the writers.
/// </summary>
public static class JsonCell
{
    public static object? ToClr(JsonElement element) => element.ValueKind switch
    {
        JsonValueKind.Null or JsonValueKind.Undefined => null,
        JsonValueKind.String => element.GetString(),
        JsonValueKind.True => true,
        JsonValueKind.False => false,
        JsonValueKind.Number => element.TryGetDouble(out var number) && double.IsFinite(number)
            ? number : throw OfficeMcpException.InvalidData("Укажите конечное число в допустимом диапазоне Excel."),
        _ => throw OfficeMcpException.InvalidData($"ячейка должна быть числом, строкой, булевым или null, получено {element.ValueKind}"),
    };

    public static object?[,] ToGrid(JsonElement[][] rows)
    {
        if (rows.Length == 0 || rows[0].Length == 0)
        {
            throw OfficeMcpException.InvalidData("массив значений пуст");
        }

        var columns = rows[0].Length;
        if (rows.Any(r => r.Length != columns))
        {
            throw OfficeMcpException.InvalidData("строки значений должны иметь одинаковую длину");
        }

        var grid = new object?[rows.Length, columns];
        for (var r = 0; r < rows.Length; r++)
        {
            for (var c = 0; c < columns; c++)
            {
                grid[r, c] = ToClr(rows[r][c]);
            }
        }

        return grid;
    }
}
