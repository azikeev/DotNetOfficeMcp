using System.Globalization;
using System.Text.Json;

namespace OfficeDotNetMCP.Infrastructure.Office;

/// <summary>Shared helpers for document metadata (Excel stage 3.6, Word stage 4.5):
/// value normalization and JSON conversion for core/app/custom properties.</summary>
internal static class DocumentPropertyValues
{
    public static string? NormalizeString(string? value) => string.IsNullOrEmpty(value) ? null : value;

    public static string ToIso(DateTime value) =>
        (value.Kind == DateTimeKind.Unspecified ? DateTime.SpecifyKind(value, DateTimeKind.Local) : value)
            .ToUniversalTime()
            .ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture);

    public static DateTime? ParseIso(string? text) =>
        DateTime.TryParse(text, CultureInfo.InvariantCulture,
            DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal, out var parsed)
            ? parsed
            : null;

    /// <summary>JSON value to a custom property value; null means 'delete the property'.</summary>
    public static object? FromJson(string name, JsonElement value) => value.ValueKind switch
    {
        JsonValueKind.Null or JsonValueKind.Undefined => null,
        JsonValueKind.String => value.GetString(),
        JsonValueKind.True => true,
        JsonValueKind.False => false,
        JsonValueKind.Number => value.TryGetInt32(out var i) ? i : value.GetDouble(),
        _ => throw OfficeMcpException.InvalidData(
            $"свойство '{name}': значение должно быть строкой, числом, булевым или null (null удаляет свойство)"),
    };

    public static void ValidateName(string name)
    {
        if (string.IsNullOrWhiteSpace(name) || name.Length > 255)
        {
            throw OfficeMcpException.InvalidData("имя пользовательского свойства должно быть непустым и не длиннее 255 символов");
        }
    }

    /// <summary>Normalizes a value read from COM/XML: empty strings to null, dates to ISO 8601 UTC,
    /// whole numbers to int (COM may surface them as double/decimal), other numbers to double.</summary>
    public static object? NormalizeRead(object? value) => value switch
    {
        null => null,
        string s => NormalizeString(s),
        DateTime d => ToIso(d),
        bool or int => value,
        byte or sbyte or short or ushort or uint or long or ulong or float or double or decimal => NormalizeNumber(value),
        _ => value,
    };

    private static object NormalizeNumber(object value)
    {
        var d = Convert.ToDouble(value, CultureInfo.InvariantCulture);
        return !double.IsInfinity(d) && d is >= int.MinValue and <= int.MaxValue && Math.Floor(d) == d
            ? (object)(int)d
            : d;
    }
}
