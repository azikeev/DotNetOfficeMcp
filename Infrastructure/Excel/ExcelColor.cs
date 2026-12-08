using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Excel;

/// <summary>
/// Shared '#RRGGBB' color parsing for formatting tools. Produces the ARGB hex used by Open XML
/// and the OLE color (r + g&lt;&lt;8 + b&lt;&lt;16) used by COM Font.Color/Interior.Color.
/// </summary>
internal static class ExcelColor
{
    /// <summary>Parses '#RRGGBB' (or 'RRGGBB') into its byte components.</summary>
    public static (byte R, byte G, byte B) ParseRgb(string hex)
    {
        var text = hex.Trim();
        if (text.StartsWith('#'))
        {
            text = text[1..];
        }

        if (text.Length != 6 || !IsHex(text))
        {
            throw OfficeMcpException.InvalidData($"цвет должен быть в формате '#RRGGBB', получено '{hex}'");
        }

        return (
            Convert.ToByte(text[0..2], 16),
            Convert.ToByte(text[2..4], 16),
            Convert.ToByte(text[4..6], 16));
    }

    /// <summary>Open XML ARGB hex (alpha FF), e.g. '#FF8000' -> 'FFFF8000'.</summary>
    public static string ToArgb(string hex)
    {
        var (r, g, b) = ParseRgb(hex);
        return $"FF{r:X2}{g:X2}{b:X2}";
    }

    /// <summary>OLE automation color for COM (red low byte, blue high byte).</summary>
    public static double ToOle(string hex)
    {
        var (r, g, b) = ParseRgb(hex);
        return r + (g << 8) + (b << 16);
    }

    private static bool IsHex(string text)
    {
        foreach (var c in text)
        {
            if (!Uri.IsHexDigit(c))
            {
                return false;
            }
        }

        return true;
    }
}