namespace OfficeDotNetMCP.Infrastructure.Word;

/// <summary>Seed paragraph for document creation; style is a canonical name (Normal, Heading1..9, Title, ...).</summary>
public sealed record ParagraphSeed(string Text, string? Style = null);

public sealed record ParagraphInfo(int Index, string Style, string Text);

public sealed record ReadTextResult(int TotalParagraphs, int StartIndex, ParagraphInfo[] Paragraphs, int? NextIndex);

public sealed record HeadingInfo(int Index, int Level, string Text);

public sealed record DocumentStructure(int TotalParagraphs, HeadingInfo[] Headings, int TableCount, int ImageCount, int SectionCount);

public sealed record InsertResult(int InsertedCount, int FirstIndex, int TotalParagraphs);

public sealed record DeleteResult(int DeletedCount, int TotalParagraphs);

public sealed record ReplaceMatch(int ParagraphIndex, int CharStart);

public sealed record ReplaceResult(int ReplacedCount, ReplaceMatch[] Matches);

/// <summary>
/// Format attributes for word_*_set_format; only non-null values are applied.
/// Bold/Italic/Underline/Size/Color/Font are character-level (applied to the char range);
/// Alignment/Style/SpaceBefore/SpaceAfter/LineSpacing/List/KeepWithNext/KeepTogether are paragraph-level.
/// </summary>
public sealed record WordFormatSpec(
    bool? Bold = null,
    bool? Italic = null,
    bool? Underline = null,
    double? Size = null,
    string? Color = null,
    string? Font = null,
    string? Alignment = null,
    string? Style = null,
    double? SpaceBefore = null,
    double? SpaceAfter = null,
    double? LineSpacing = null,
    string? List = null,
    bool? KeepWithNext = null,
    bool? KeepTogether = null);

public sealed record FormatResult(int ParagraphIndex, int CharStart, int CharEnd, string[] Applied);

public sealed record HeaderFooterResult(string Part, string Text, bool PageNumber, string Alignment);

/// <summary>Page setup attributes for word_*_set_page_setup; only non-null values are applied. Margins in points.</summary>
public sealed record WordPageSetupSpec(
    string? Orientation = null,
    string? PaperSize = null,
    double? MarginTop = null,
    double? MarginBottom = null,
    double? MarginLeft = null,
    double? MarginRight = null);

public sealed record PageSetupResult(string Orientation, string PaperSize,
    double MarginTop, double MarginBottom, double MarginLeft, double MarginRight);

public sealed record CreateTableResult(int TableIndex, int Rows, int Columns);

/// <summary>Physical cells per row; merged cells are not expanded into a logical grid.</summary>
public sealed record ReadTableResult(int TableIndex, int Rows, int Columns, string[][] Cells);

public sealed record WriteTableResult(int TableIndex, int Rows, int Columns, string Operation,
    int? Row, int? Column, int AppendedRows);

public sealed record InsertImageResult(int ParagraphIndex, double Width, double Height);

/// <summary>Open document description; Path is the full file name (just the name for never-saved documents).</summary>
public sealed record WordDocumentInfo(string Name, string Path, bool Saved);

public sealed record ExportPdfResult(string Path, int Pages);

public sealed record UpdateTocResult(int TocCount, bool Inserted, int FieldsUpdated);

/// <summary>Document metadata; Created/Modified are read-only ISO 8601 UTC. Custom values are
/// string/number/boolean; date-valued custom properties are returned as ISO 8601 strings.</summary>
public sealed record WordDocumentProperties(
    string? Title,
    string? Subject,
    string? Author,
    string? Keywords,
    string? Description,
    string? Category,
    string? Company,
    string? Manager,
    string? LastModifiedBy,
    string? Created,
    string? Modified,
    IReadOnlyDictionary<string, object?> Custom);

/// <summary>Metadata update for word_*_set_properties; only non-null fields change,
/// an empty string clears a built-in property, a null custom value deletes the property.</summary>
public sealed record WordPropertiesSpec(
    string? Title = null,
    string? Subject = null,
    string? Author = null,
    string? Keywords = null,
    string? Description = null,
    string? Category = null,
    string? Company = null,
    string? Manager = null,
    IReadOnlyDictionary<string, System.Text.Json.JsonElement>? Custom = null);

/// <summary>Comment anchored to a paragraph char range (0-based, end exclusive).
/// Id is the w:id in file mode and the 1-based Comments index in live mode.
/// EndParagraphIndex is the range's final paragraph for cross-paragraph ranges;
/// null means the range ends in ParagraphIndex (live mode clamps to the start paragraph).</summary>
public sealed record WordCommentInfo(int Id, int ParagraphIndex, int CharStart, int CharEnd,
    string Author, string? Date, string Text, int? EndParagraphIndex = null);

public sealed record WordCommentResult(int? CommentId, bool Commented);
