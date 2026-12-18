using System.Globalization;
using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Excel;

/// <summary>Shared text helpers for find/replace across file and live modes.</summary>
internal static class CellText
{
    public static bool ParseLookIn(string lookIn) => lookIn?.ToLowerInvariant() switch
    {
        "values" or null or "" => false,
        "formulas" => true,
        _ => throw OfficeMcpException.InvalidData($"lookIn должен быть 'values' или 'formulas', получено '{lookIn}'"),
    };

    public static string? SearchText(object? value, string? formula, bool inFormulas)
    {
        if (inFormulas && formula is not null)
        {
            return formula;
        }

        return ValueToText(value);
    }

    public static string? ValueToText(object? value) => value switch
    {
        null => null,
        bool b => b ? "TRUE" : "FALSE",
        double d => d.ToString("R", CultureInfo.InvariantCulture),
        string s => s,
        _ => Convert.ToString(value, CultureInfo.InvariantCulture),
    };

    public static bool Matches(string text, string query, bool whole, StringComparison comparison) =>
        whole ? string.Equals(text, query, comparison) : text.Contains(query, comparison);

    /// <summary>Turns replacement text into a cell value: '=...' formula, boolean, number or string.</summary>
    public static object? ToCellContent(string text)
    {
        if (text.StartsWith('='))
        {
            return text;
        }

        if (bool.TryParse(text, out var b))
        {
            return b;
        }

        if (double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var d))
        {
            if (!double.IsFinite(d))
                throw OfficeMcpException.InvalidData("Для замены укажите конечное число.");
            return d;
        }

        return text;
    }
}
