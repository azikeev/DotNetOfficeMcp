using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Excel;

internal static class ExcelValidation
{
    internal static void ValidateSheetName(string name)
    {
        if (string.IsNullOrWhiteSpace(name) || name.Length > 31)
        {
            throw OfficeMcpException.InvalidSheetName(name, "длина должна быть от 1 до 31 символа");
        }

        if (name.IndexOfAny(['[', ']', ':', '*', '?', '/', '\\']) >= 0)
        {
            throw OfficeMcpException.InvalidSheetName(name, "содержит запрещённые символы");
        }

        if (name.StartsWith('\'') || name.EndsWith('\''))
        {
            throw OfficeMcpException.InvalidSheetName(name, "не должно начинаться или заканчиваться апострофом");
        }
    }

    internal static void ValidateRowSettings(double? height, bool? hidden)
    {
        if (height is null && hidden is null)
        {
            throw OfficeMcpException.InvalidData("укажите height и/или hidden");
        }

        if (height is { } h && !(h > 0 && h <= 409))
        {
            throw OfficeMcpException.InvalidData("высота строки должна быть больше 0 и не более 409 пунктов");
        }
    }
}
