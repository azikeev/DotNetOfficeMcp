using System.Text.RegularExpressions;
using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Excel;

/// <summary>Validation of defined (range) names shared by file and live modes.</summary>
public static partial class ExcelName
{
    [GeneratedRegex(@"^[A-Za-z_\\][A-Za-z0-9_.\\]*$", RegexOptions.CultureInvariant)]
    private static partial Regex NamePattern();

    [GeneratedRegex(@"^[Rr][0-9]+[Cc][0-9]+$", RegexOptions.CultureInvariant)]
    private static partial Regex R1C1Pattern();

    public static void Validate(string name)
    {
        if (string.IsNullOrWhiteSpace(name) || name.Length > 255)
        {
            throw OfficeMcpException.InvalidName(name ?? "", "длина должна быть от 1 до 255 символов");
        }

        if (!NamePattern().IsMatch(name))
        {
            throw OfficeMcpException.InvalidName(name, "допустимы буквы, цифры, '.', '_', '\\'; первый символ — буква или '_'");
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