using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Excel;

/// <summary>
/// Convert '#RRGGBB' to the OLE color used by COM Font.Color and Interior.Color.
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
