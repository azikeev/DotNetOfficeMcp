using System.Text.RegularExpressions;
using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Excel;

/// <summary>Validation of defined (range) names shared by file and live modes.</summary>
public static partial class ExcelName
{
    [GeneratedRegex(@"^[A-Za-z_\\][A-Za-z0-9_.\\]*$", RegexOptions.CultureInvariant)]
    private static partial Regex NamePattern();

    [GeneratedRegex(@"^[\p{L}_\\][\p{L}\p{Nd}_.\\]*$", RegexOptions.CultureInvariant)]
    private static partial Regex PivotNamePattern();

    [GeneratedRegex(@"^[Rr][0-9]+[Cc][0-9]+$", RegexOptions.CultureInvariant)]
    private static partial Regex R1C1Pattern();

    public static void Validate(string name) =>
        ValidateWith(name, NamePattern(), "допустимы буквы, цифры, '.', '_', '\\'; первый символ — буква или '_'");

    /// <summary>
    /// Pivot table names follow Excel's name rules, which allow any letters (ru-RU Excel
    /// itself generates 'СводнаяТаблица1'), unlike the ASCII-only defined/table names.
    /// </summary>
    public static void ValidatePivot(string name) =>
        ValidateWith(name, PivotNamePattern(), "допустимы буквы (в т.ч. кириллица), цифры, '.', '_', '\\'; первый символ — буква или '_'");

    private static void ValidateWith(string name, Regex pattern, string allowedChars)
    {
        if (string.IsNullOrWhiteSpace(name) || name.Length > 255)
        {
            throw OfficeMcpException.InvalidName(name ?? "", "длина должна быть от 1 до 255 символов");
        }

        if (!pattern.IsMatch(name))
        {
            throw OfficeMcpException.InvalidName(name, allowedChars);
        }

        if (R1C1Pattern().IsMatch(name))
        {
            throw OfficeMcpException.InvalidName(name, "имя не должно выглядеть как ссылка R1C1");
        }

        if (CellRef.TryParse(name, out _))
        {
            throw OfficeMcpException.InvalidName(name, "имя не должно выглядеть как ссылка A1");
        }
    }

    /// <summary>Normalizes a reference to the '=...' form used by COM; XML stores it without '='.</summary>
    public static string NormalizeRefersTo(string refersTo)
    {
        if (string.IsNullOrWhiteSpace(refersTo))
        {
            throw OfficeMcpException.InvalidData("ссылка имени (refersTo) пуста");
        }

        return refersTo.StartsWith('=') ? refersTo : "=" + refersTo;
    }
}
