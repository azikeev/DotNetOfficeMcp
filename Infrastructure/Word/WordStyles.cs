using OfficeDotNetMCP.Infrastructure.Office;
using WordBuiltinStyle = Microsoft.Office.Interop.Word.WdBuiltinStyle;

namespace OfficeDotNetMCP.Infrastructure.Word;

internal sealed record WordStyleEntry(string Canonical, string XmlName, WordBuiltinStyle Builtin, int HeadingLevel = 0);

/// <summary>
/// Locale-independent style catalog: canonical names exposed to the agent map to Open XML
/// style names (w:name) in file mode and to WdBuiltinStyle ids in live mode. Localized style
/// names ("Заголовок 1") never appear in the API.
/// </summary>
internal static class WordStyles
{
    public static readonly WordStyleEntry[] Catalog =
    [
        new("Normal", "normal", WordBuiltinStyle.wdStyleNormal),
        new("Heading1", "heading 1", WordBuiltinStyle.wdStyleHeading1, 1),
        new("Heading2", "heading 2", WordBuiltinStyle.wdStyleHeading2, 2),
        new("Heading3", "heading 3", WordBuiltinStyle.wdStyleHeading3, 3),
        new("Heading4", "heading 4", WordBuiltinStyle.wdStyleHeading4, 4),
        new("Heading5", "heading 5", WordBuiltinStyle.wdStyleHeading5, 5),
        new("Heading6", "heading 6", WordBuiltinStyle.wdStyleHeading6, 6),
        new("Heading7", "heading 7", WordBuiltinStyle.wdStyleHeading7, 7),
        new("Heading8", "heading 8", WordBuiltinStyle.wdStyleHeading8, 8),
        new("Heading9", "heading 9", WordBuiltinStyle.wdStyleHeading9, 9),
        new("Title", "title", WordBuiltinStyle.wdStyleTitle),
        new("Subtitle", "subtitle", WordBuiltinStyle.wdStyleSubtitle),
        new("Quote", "quote", WordBuiltinStyle.wdStyleQuote),
        new("IntenseQuote", "intense quote", WordBuiltinStyle.wdStyleIntenseQuote),
        new("ListParagraph", "list paragraph", WordBuiltinStyle.wdStyleListParagraph),
        new("Caption", "caption", WordBuiltinStyle.wdStyleCaption),
    ];

    public static WordStyleEntry Resolve(string? style)
    {
        var name = string.IsNullOrWhiteSpace(style) ? "Normal" : style.Trim();
        return Catalog.FirstOrDefault(s => string.Equals(s.Canonical, name, StringComparison.OrdinalIgnoreCase))
            ?? throw OfficeMcpException.InvalidData(
                $"неизвестный стиль '{style}'. Поддерживаются: {string.Join(", ", Catalog.Select(s => s.Canonical))}.");
    }

    public static string? CanonicalFromXmlName(string xmlName) =>
        Catalog.FirstOrDefault(s => string.Equals(s.XmlName, xmlName, StringComparison.OrdinalIgnoreCase))?.Canonical;

    public static int HeadingLevel(string canonical) =>
        canonical.StartsWith("Heading", StringComparison.OrdinalIgnoreCase) &&
        int.TryParse(canonical.AsSpan(7), out var level) && level is >= 1 and <= 9
            ? level
            : 0;
}

internal static class WordValidation
{
    public const int MaxPageSize = 1000;

    public static void ValidatePage(int startIndex, int maxParagraphs, int total)
    {
        if (startIndex < 1)
        {
            throw OfficeMcpException.InvalidData("startIndex должен быть >= 1 (индексы абзацев 1-based).");
        }
        if (total > 0 && startIndex > total)
        {
            throw OfficeMcpException.InvalidData($"startIndex {startIndex} вне диапазона: в документе {total} абзацев.");
        }
        if (maxParagraphs is < 1 or > MaxPageSize)
        {
            throw OfficeMcpException.InvalidData($"maxParagraphs должен быть от 1 до {MaxPageSize}.");
        }
    }

    public static void ValidateInsert(string[] texts, string position, int? index, int total)
    {
        if (texts is null or { Length: 0 })
        {
            throw OfficeMcpException.InvalidData("texts должен содержать хотя бы один абзац.");
        }
        if (position is not ("append" or "before" or "after"))
        {
            throw OfficeMcpException.InvalidData("position должен быть append, before или after.");
        }
        if (position == "append")
        {
            if (index is not null)
            {
                throw OfficeMcpException.InvalidData("index не используется с position=append.");
            }
            return;
        }
        if (index is null or < 1)
        {
            throw OfficeMcpException.InvalidData($"position={position} требует index >= 1 (1-based индекс абзаца).");
        }
        if (index > total)
        {
            throw OfficeMcpException.InvalidData($"index {index} вне диапазона: в документе {total} абзацев.");
        }
    }

    public static void ValidateDelete(int startIndex, int endIndex, int total)
    {
        if (startIndex < 1 || endIndex < startIndex)
        {
            throw OfficeMcpException.InvalidData("требуется 1 <= startIndex <= endIndex (1-based индексы абзацев).");
        }
        if (endIndex > total)
        {
            throw OfficeMcpException.InvalidData($"endIndex {endIndex} вне диапазона: в документе {total} абзацев.");
        }
    }

    public static void ValidateReplace(string find, string replace, int maxReplacements)
    {
        if (string.IsNullOrEmpty(find))
        {
            throw OfficeMcpException.InvalidData("find не должен быть пустым.");
        }
        if (find.AsSpan().IndexOfAny('\r', '\n', '\v') >= 0 || replace.AsSpan().IndexOfAny('\r', '\n', '\v') >= 0)
        {
            throw OfficeMcpException.InvalidData("find/replace не должны содержать переводы строк (замена работает внутри абзаца).");
        }
        if (maxReplacements < 1)
        {
            throw OfficeMcpException.InvalidData("maxReplacements должен быть >= 1.");
        }
    }

    public static string NormalizePosition(string? position) =>
        string.IsNullOrWhiteSpace(position) ? "append" : position.Trim().ToLowerInvariant();

    public static string NormalizeAlignment(string? alignment)
    {
        var value = alignment?.Trim().ToLowerInvariant();
        return value is null or "" ? "left" : value is "left" or "center" or "right" or "justify"
            ? value
            : throw OfficeMcpException.InvalidData("alignment должен быть left, center, right или justify.");
    }

    public static string NormalizeList(string? list)
    {
        var value = list?.Trim().ToLowerInvariant();
        return value is "bullet" or "number" or "none"
            ? value
            : throw OfficeMcpException.InvalidData("list должен быть bullet, number или none.");
    }

    public static void ValidateFormatSpec(WordFormatSpec spec, int? charStart, int? charEnd)
    {
        if (spec.Bold is null && spec.Italic is null && spec.Underline is null && spec.Size is null
            && spec.Color is null && spec.Font is null && spec.Alignment is null && spec.Style is null
            && spec.SpaceBefore is null && spec.SpaceAfter is null && spec.LineSpacing is null && spec.List is null
            && spec.KeepWithNext is null && spec.KeepTogether is null)
        {
            throw OfficeMcpException.InvalidData("передайте хотя бы один атрибут форматирования.");
        }
        if (spec.Size is < 1 or > 1638)
        {
            throw OfficeMcpException.InvalidData("size должен быть от 1 до 1638 пунктов.");
        }
        if (spec.Color is not null && !System.Text.RegularExpressions.Regex.IsMatch(spec.Color, "^[0-9a-fA-F]{6}$"))
        {
            throw OfficeMcpException.InvalidData("color должен быть hex-строкой RRGGBB (например FF0000).");
        }
        if (spec.Font is not null && string.IsNullOrWhiteSpace(spec.Font))
        {
            throw OfficeMcpException.InvalidData("font не должен быть пустым.");
        }
        if (spec.Alignment is not null)
        {
            NormalizeAlignment(spec.Alignment);
        }
        if (spec.Style is not null)
        {
            WordStyles.Resolve(spec.Style);
        }
        if (spec.SpaceBefore is < 0 or > 1584 || spec.SpaceAfter is < 0 or > 1584)
        {
            throw OfficeMcpException.InvalidData("spaceBefore/spaceAfter должны быть от 0 до 1584 пунктов.");
        }
        if (spec.LineSpacing is < 0.5 or > 10)
        {
            throw OfficeMcpException.InvalidData("lineSpacing (множитель) должен быть от 0.5 до 10.");
        }
        if (spec.List is not null)
        {
            NormalizeList(spec.List);
        }
        if (charStart is < 0 || charEnd is < 1 || charStart is not null && charEnd is not null && charEnd <= charStart)
        {
            throw OfficeMcpException.InvalidData("требуется 0 <= charStart < charEnd (0-based, charEnd не включается).");
        }
    }

    public static bool HasCharAttributes(WordFormatSpec spec) =>
        spec.Bold is not null || spec.Italic is not null || spec.Underline is not null
        || spec.Size is not null || spec.Color is not null || spec.Font is not null;

    public static void ValidateCharRange(int charStart, int charEnd, int textLength)
    {
        if (textLength == 0)
        {
            throw OfficeMcpException.InvalidData("абзац пуст: символьное форматирование неприменимо.");
        }
        if (charStart >= charEnd)
        {
            throw OfficeMcpException.InvalidData("требуется charStart < charEnd (0-based, charEnd не включается).");
        }
        if (charEnd > textLength)
        {
            throw OfficeMcpException.InvalidData($"charEnd {charEnd} вне диапазона: в абзаце {textLength} символов.");
        }
    }

    public static string NormalizeHeaderFooterPart(string part)
    {
        var value = part?.Trim().ToLowerInvariant();
        return value is "header" or "footer"
            ? value
            : throw OfficeMcpException.InvalidData("part должен быть header или footer.");
    }

    public static void ValidatePageSetup(WordPageSetupSpec spec)
    {
        if (spec.Orientation is null && spec.PaperSize is null && spec.MarginTop is null
            && spec.MarginBottom is null && spec.MarginLeft is null && spec.MarginRight is null)
        {
            throw OfficeMcpException.InvalidData("передайте хотя бы один параметр страницы.");
        }
        if (spec.Orientation is not null && WordPageSizes.NormalizeOrientation(spec.Orientation) is null)
        {
            throw OfficeMcpException.InvalidData("orientation должен быть portrait или landscape.");
        }
        if (spec.PaperSize is not null && WordPageSizes.Resolve(spec.PaperSize) is null)
        {
            throw OfficeMcpException.InvalidData($"paperSize должен быть: {string.Join(", ", WordPageSizes.Catalog.Select(p => p.Name))}.");
        }
        foreach (var margin in new[] { spec.MarginTop, spec.MarginBottom, spec.MarginLeft, spec.MarginRight })
        {
            if (margin is < 0 or > 1584)
            {
                throw OfficeMcpException.InvalidData("поля должны быть от 0 до 1584 пунктов.");
            }
        }
    }

    // Stage 4.3: tables and images.

    public const int MaxTableColumns = 63;

    public static string NormalizeTableStyle(string? style)
    {
        var value = string.IsNullOrWhiteSpace(style) ? "grid" : style.Trim().ToLowerInvariant();
        return value is "grid" or "none"
            ? value
            : throw OfficeMcpException.InvalidData("style таблицы должен быть grid или none.");
    }

    public static void ValidateTableData(string[][] data)
    {
        if (data is null or { Length: 0 } || data[0] is null or { Length: 0 })
        {
            throw OfficeMcpException.InvalidData("data должна содержать хотя бы одну строку и один столбец.");
        }
        var cols = data[0].Length;
        if (cols > MaxTableColumns)
        {
            throw OfficeMcpException.InvalidData($"число столбцов не должно превышать {MaxTableColumns} (ограничение Word).");
        }
        if (data.Any(row => row is null || row.Length != cols))
        {
            throw OfficeMcpException.InvalidData("data должна быть прямоугольной: одинаковое число ячеек в каждой строке.");
        }
    }

    public static void ValidateTableIndex(int tableIndex, int count)
    {
        if (tableIndex < 1 || tableIndex > count)
        {
            throw OfficeMcpException.InvalidData($"tableIndex {tableIndex} вне диапазона: в документе {count} таблиц.");
        }
    }

    public static void ValidateAnchorParagraph(int? paragraphIndex, int total)
    {
        if (paragraphIndex is null)
        {
            return;
        }
        if (paragraphIndex < 1 || paragraphIndex > total)
        {
            throw OfficeMcpException.InvalidData($"paragraphIndex {paragraphIndex} вне диапазона: в документе {total} абзацев.");
        }
    }

    public static void ValidateWriteTable(int? row, int? col, string? text, string[][]? appendRows, int rows, int columns)
    {
        var cellOp = row is not null || col is not null || text is not null;
        var appendOp = appendRows is not null;
        if (cellOp == appendOp)
        {
            throw OfficeMcpException.InvalidData("передайте ровно одну операцию: row+col+text (запись ячейки) или appendRows (добавление строк).");
        }
        if (cellOp)
        {
            if (row is null || col is null || text is null)
            {
                throw OfficeMcpException.InvalidData("запись ячейки требует row, col и text одновременно (text может быть пустой строкой).");
            }
            if (row < 1 || row > rows)
            {
                throw OfficeMcpException.InvalidData($"row {row} вне диапазона: в таблице {rows} строк.");
            }
            if (col < 1)
            {
                throw OfficeMcpException.InvalidData("col должен быть >= 1 (1-based индекс ячейки в строке).");
            }
        }
        else
        {
            ValidateTableData(appendRows!);
            if (appendRows![0].Length != columns)
            {
                throw OfficeMcpException.InvalidData($"appendRows: число столбцов ({appendRows[0].Length}) должно совпадать с таблицей ({columns}).");
            }
        }
    }

    public static void ValidateImageDimensions(double? width, double? height)
    {
        if (width is <= 0 or > 1584 || height is <= 0 or > 1584)
        {
            throw OfficeMcpException.InvalidData("width/height должны быть от 0 (исключительно) до 1584 пунктов.");
        }
    }

    // Stage 4.5: metadata and comments.

    public static void ValidateCommentSpec(int? paragraphIndex, string? text, int? commentId)
    {
        if (commentId is not null)
        {
            if (!string.IsNullOrEmpty(text))
            {
                throw OfficeMcpException.InvalidData("commentId используется только для удаления: text должен быть пустым или отсутствовать.");
            }
            if (commentId < 1)
            {
                throw OfficeMcpException.InvalidData("commentId должен быть >= 1.");
            }
            return;
        }
        if (paragraphIndex is null)
        {
            throw OfficeMcpException.InvalidData("paragraphIndex обязателен для привязки комментария (или передайте commentId для удаления).");
        }
    }

    public static void ValidateCommentRange(int charStart, int charEnd, int textLength)
    {
        if (textLength == 0)
        {
            if (charStart != 0 || charEnd != 0)
            {
                throw OfficeMcpException.InvalidData("абзац пуст: комментарий привязывается к абзацу целиком (charStart=charEnd=0).");
            }
            return;
        }
        if (charStart < 0 || charStart >= charEnd)
        {
            throw OfficeMcpException.InvalidData("требуется 0 <= charStart < charEnd (0-based, charEnd не включается).");
        }
        if (charEnd > textLength)
        {
            throw OfficeMcpException.InvalidData($"charEnd {charEnd} вне диапазона: в абзаце {textLength} символов.");
        }
    }
}

internal sealed record WordPaperSize(string Name, uint WidthTwips, uint HeightTwips);

/// <summary>Paper catalog in portrait orientation; sizes in twips (1 pt = 20 twips).</summary>
internal static class WordPageSizes
{
    public static readonly WordPaperSize[] Catalog =
    [
        new("a4", 11906, 16838),
        new("a3", 16838, 23811),
        new("a5", 8391, 11906),
        new("letter", 12240, 15840),
        new("legal", 12240, 20160),
    ];

    public static WordPaperSize? Resolve(string? name) =>
        Catalog.FirstOrDefault(p => string.Equals(p.Name, name?.Trim(), StringComparison.OrdinalIgnoreCase));

    public static string? NormalizeOrientation(string? orientation)
    {
        var value = orientation?.Trim().ToLowerInvariant();
        return value is "portrait" or "landscape" ? value : null;
    }

    public static string NameFromDimensions(uint width, uint height)
    {
        var (w, h) = width <= height ? (width, height) : (height, width);
        return Catalog.FirstOrDefault(p => p.WidthTwips == w && p.HeightTwips == h)?.Name ?? "custom";
    }
}
