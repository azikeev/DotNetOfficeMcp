using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;
using OfficeDotNetMCP.Infrastructure.Word;

namespace OfficeDotNetMCP.Tools;

/// <summary>
/// File-mode tools: work with .docx on disk via Open XML, no installed Word required.
/// Paragraphs are addressed by 1-based index among top-level body paragraphs (table cell
/// paragraphs are not counted). Styles are canonical locale-independent names.
/// </summary>
[McpServerToolType]
public sealed class WordFileTools(OpenXmlDocumentService documents)
{
    [McpServerTool(Name = "word_file_create_document", Idempotent = false)]
    [Description("Create a new .docx document on disk without Word. Fails if the file already exists. " +
                 "Seed paragraphs: {text, style}; style is a canonical name (Normal, Heading1..Heading9, Title, " +
                 "Subtitle, Quote, IntenseQuote, ListParagraph, Caption); defaults to Normal.")]
    public object CreateDocument(
        [Description("Path of the .docx file to create")] string path,
        [Description("Initial paragraphs; defaults to a single empty paragraph")] ParagraphSeed[]? paragraphs = null)
    {
        var full = documents.CreateDocument(path, paragraphs);
        return new { path = full, totalParagraphs = documents.ReadText(full, 1, 1).TotalParagraphs };
    }

    [McpServerTool(Name = "word_file_read_text", ReadOnly = true, Idempotent = true)]
    [Description("Read paragraphs of a .docx file on disk (no Word required): 1-based index, canonical style, text. " +
                 "Paginated: startIndex + maxParagraphs; nextIndex is null when the end is reached. " +
                 "Table cell paragraphs are not counted. Line breaks inside a paragraph are returned as \\n.")]
    public ReadTextResult ReadText(
        [Description("Path of the .docx file")] string path,
        [Description("1-based index of the first paragraph to read")] int startIndex = 1,
        [Description("Maximum paragraphs to return (1-1000)")] int maxParagraphs = 200) =>
        documents.ReadText(path, startIndex, maxParagraphs);

    [McpServerTool(Name = "word_file_get_structure", ReadOnly = true, Idempotent = true)]
    [Description("Get the structure of a .docx file on disk: headings (paragraph index, level 1-9, text), " +
                 "counts of top-level tables, images and sections, total paragraph count.")]
    public DocumentStructure GetStructure(
        [Description("Path of the .docx file")] string path) =>
        documents.GetStructure(path);

    [McpServerTool(Name = "word_file_insert_paragraphs", Idempotent = false)]
    [Description("Insert paragraphs into a .docx file on disk. position: append (end, default), before or after " +
                 "a 1-based paragraph index. All inserted paragraphs get the given canonical style (default Normal). " +
                 "pageBreakBefore starts the first inserted paragraph on a new page. \\n in text is a line break " +
                 "within the paragraph. Fails if the file is locked by Word (use word_live_* instead).")]
    public InsertResult InsertParagraphs(
        [Description("Path of the .docx file")] string path,
        [Description("Paragraph texts to insert (at least one)")] string[] texts,
        [Description("Canonical style for all inserted paragraphs")] string? style = null,
        [Description("append | before | after")] string? position = null,
        [Description("1-based anchor paragraph index (required for before/after)")] int? index = null,
        [Description("Start the first inserted paragraph on a new page")] bool pageBreakBefore = false) =>
        documents.InsertParagraphs(path, texts, style, position, index, pageBreakBefore);

    [McpServerTool(Name = "word_file_delete_paragraphs", Destructive = true, Idempotent = false)]
    [Description("Delete paragraphs startIndex..endIndex (1-based, inclusive) from a .docx file on disk. " +
                 "endIndex defaults to startIndex (single paragraph). Deleting all paragraphs leaves one empty " +
                 "paragraph. Fails if the file is locked by Word (use word_live_* instead).")]
    public DeleteResult DeleteParagraphs(
        [Description("Path of the .docx file")] string path,
        [Description("1-based index of the first paragraph to delete")] int startIndex,
        [Description("1-based index of the last paragraph to delete (inclusive)")] int? endIndex = null) =>
        documents.DeleteParagraphs(path, startIndex, endIndex);

    [McpServerTool(Name = "word_file_replace_text", Idempotent = false)]
    [Description("Replace text within paragraphs of a .docx file on disk. Returns the replacement count and " +
                 "positions (paragraph index + character offset in the original paragraph text, before any " +
                 "replacements). matchCase/wholeWord optional; maxReplacements " +
                 "caps the total. Replacement edits text in place: per-run formatting, hyperlinks, bookmarks, " +
                 "fields, comments and images are preserved. find/replace must not contain line breaks.")]
    public ReplaceResult ReplaceText(
        [Description("Path of the .docx file")] string path,
        [Description("Text to find (non-empty, no line breaks)")] string find,
        [Description("Replacement text (empty string deletes the match)")] string replace,
        [Description("Case-sensitive search")] bool matchCase = false,
        [Description("Match whole words only")] bool wholeWord = false,
        [Description("Maximum total replacements")] int maxReplacements = 1000) =>
        documents.ReplaceText(path, find, replace, matchCase, wholeWord, maxReplacements);

    [McpServerTool(Name = "word_file_set_format", Idempotent = false)]
    [Description("Format a paragraph (1-based index) of a .docx file on disk. Only passed attributes change. " +
                 "Character attributes (bold/italic/underline/size/color/font) apply to charStart..charEnd " +
                 "(0-based, end exclusive; default: whole paragraph); color is hex RRGGBB, size in points. " +
                 "Paragraph attributes: alignment (left/center/right/justify), style (canonical name), " +
                 "spaceBefore/spaceAfter (points), lineSpacing (multiple, e.g. 1.5), list (bullet/number/none), " +
                 "keepWithNext (keep on the same page as the next paragraph), keepTogether (no page break inside). " +
                 "Text inside hyperlinks/fields is not reformatted. Fails if the file is locked by Word.")]
    public FormatResult SetFormat(
        [Description("Path of the .docx file")] string path,
        [Description("1-based paragraph index")] int paragraphIndex,
        [Description("0-based first character to format (inclusive)")] int? charStart = null,
        [Description("0-based end of the character range (exclusive)")] int? charEnd = null,
        [Description("Bold on/off")] bool? bold = null,
        [Description("Italic on/off")] bool? italic = null,
        [Description("Underline on/off")] bool? underline = null,
        [Description("Font size in points (1-1638)")] double? size = null,
        [Description("Text color, hex RRGGBB")] string? color = null,
        [Description("Font name")] string? font = null,
        [Description("left | center | right | justify")] string? alignment = null,
        [Description("Canonical paragraph style name")] string? style = null,
        [Description("Space before paragraph in points")] double? spaceBefore = null,
        [Description("Space after paragraph in points")] double? spaceAfter = null,
        [Description("Line spacing multiple (0.5-10, e.g. 1.5)")] double? lineSpacing = null,
        [Description("bullet | number | none")] string? list = null,
        [Description("Keep paragraph on the same page as the next paragraph")] bool? keepWithNext = null,
        [Description("Keep all lines of the paragraph on one page")] bool? keepTogether = null) =>
        documents.SetFormat(path, paragraphIndex, charStart, charEnd,
            new WordFormatSpec(bold, italic, underline, size, color, font, alignment, style, spaceBefore, spaceAfter, lineSpacing, list, keepWithNext, keepTogether));

    [McpServerTool(Name = "word_file_set_header_footer", Idempotent = false)]
    [Description("Set the default header or footer of a .docx file on disk (single-section documents). " +
                 "Replaces the whole header/footer content: text plus an optional PAGE number field " +
                 "(appended after a tab when text is non-empty). Empty text without pageNumber clears it.")]
    public HeaderFooterResult SetHeaderFooter(
        [Description("Path of the .docx file")] string path,
        [Description("header | footer")] string part,
        [Description("Header/footer text")] string text = "",
        [Description("Append a page number field")] bool pageNumber = false,
        [Description("left | center | right | justify")] string? alignment = null) =>
        documents.SetHeaderFooter(path, part, text, pageNumber, alignment);

    [McpServerTool(Name = "word_file_set_page_setup", Idempotent = false)]
    [Description("Set page setup of a .docx file on disk (single-section documents): orientation " +
                 "(portrait/landscape), paperSize (a4/a3/a5/letter/legal), margins in points. " +
                 "Only passed attributes change. Returns the effective page setup.")]
    public PageSetupResult SetPageSetup(
        [Description("Path of the .docx file")] string path,
        [Description("portrait | landscape")] string? orientation = null,
        [Description("a4 | a3 | a5 | letter | legal")] string? paperSize = null,
        [Description("Top margin in points")] double? marginTop = null,
        [Description("Bottom margin in points")] double? marginBottom = null,
        [Description("Left margin in points")] double? marginLeft = null,
        [Description("Right margin in points")] double? marginRight = null) =>
        documents.SetPageSetup(path, new WordPageSetupSpec(orientation, paperSize, marginTop, marginBottom, marginLeft, marginRight));

    [McpServerTool(Name = "word_file_create_table", Idempotent = false)]
    [Description("Insert a table into a .docx file on disk after a 1-based paragraph index " +
                 "(default: end of document). data is a rectangular array of rows of cell texts; " +
                 "\\n in a cell is a line break. hasHeader bolds the first row and repeats it on " +
                 "page breaks. style: grid (single 0.5pt borders, default) or none. Returns the " +
                 "1-based table index among top-level tables. Fails if the file is locked by Word.")]
    public CreateTableResult CreateTable(
        [Description("Path of the .docx file")] string path,
        [Description("Rectangular cell texts: rows of equal-length string arrays")] string[][] data,
        [Description("1-based paragraph index to insert after (default: end)")] int? paragraphIndex = null,
        [Description("Bold first row and repeat it as header on page breaks")] bool hasHeader = false,
        [Description("grid | none")] string? style = null) =>
        documents.CreateTable(path, data, paragraphIndex, hasHeader, style);

    [McpServerTool(Name = "word_file_read_table", ReadOnly = true, Idempotent = true)]
    [Description("Read a table of a .docx file on disk by 1-based index among top-level tables. " +
                 "Returns physical cells per row (merged cells are not expanded into a logical grid). " +
                 "Line breaks inside a cell are returned as \\n. Text inside block content controls " +
                 "(w:sdt) and customXml blocks (w:customXml) is included in document order; " +
                 "nested tables and text boxes are excluded. " +
                 "Fails with InvalidData if a cell holds an unrecognized Word-form block control " +
                 "whose text cannot be read fully.")]
    public ReadTableResult ReadTable(
        [Description("Path of the .docx file")] string path,
        [Description("1-based table index")] int tableIndex) =>
        documents.ReadTable(path, tableIndex);

    [McpServerTool(Name = "word_file_write_table", Idempotent = false)]
    [Description("Write to a table of a .docx file on disk. Exactly one operation: row+col+text " +
                 "(1-based, replaces the cell text; empty text clears it; existing run formatting " +
                 "is kept) or appendRows (rectangular rows with the table's column count). " +
                 "When the cell owns a field or a hyperlink, the new text is placed OUTSIDE the " +
                 "wrappers: a text-only hyperlink is removed, a hyperlink wrapping a drawing or " +
                 "bookmark/comment anchor is kept without its old label, and the new run inherits " +
                 "the formatting of the first run with visible text (direct w:vanish; an explicit " +
                 "val=false is visible). Mixed hidden/visible text is never hidden: the new text " +
                 "takes the first VISIBLE fragment's formatting. A fully hidden cell keeps its " +
                 "hidden formatting — intentionally hidden data is not revealed. " +
                 "Fails if the file is locked by Word.")]
    public WriteTableResult WriteTable(
        [Description("Path of the .docx file")] string path,
        [Description("1-based table index")] int tableIndex,
        [Description("1-based row of the cell to write")] int? row = null,
        [Description("1-based column of the cell to write")] int? col = null,
        [Description("New cell text (may be empty to clear)")] string? text = null,
        [Description("Rows to append at the table end")] string[][]? appendRows = null) =>
        documents.WriteTable(path, tableIndex, row, col, text, appendRows);

    [McpServerTool(Name = "word_file_insert_image", Idempotent = false)]
    [Description("Insert an image (png/jpeg/gif/bmp) into a .docx file on disk as a new inline " +
                 "paragraph after a 1-based paragraph index (default: end of document). " +
                 "width/height in points: one preserves the aspect ratio, none uses the natural " +
                 "size at 96 DPI. Returns the new paragraph index and effective size in points.")]
    public InsertImageResult InsertImage(
        [Description("Path of the .docx file")] string path,
        [Description("Path of the image file (png/jpeg/gif/bmp)")] string imagePath,
        [Description("1-based paragraph index to insert after (default: end)")] int? paragraphIndex = null,
        [Description("Image width in points (max 1584)")] double? width = null,
        [Description("Image height in points (max 1584)")] double? height = null) =>
        documents.InsertImage(path, imagePath, paragraphIndex, width, height);

    [McpServerTool(Name = "word_file_get_properties", ReadOnly = true, Idempotent = true)]
    [Description("Read document metadata from a .docx file on disk: title, subject, author, keywords, " +
                 "description, category, company, manager, lastModifiedBy, created/modified (read-only " +
                 "ISO 8601 UTC) and custom properties. Custom values are string/number/boolean; date-valued " +
                 "custom properties are returned as ISO 8601 strings. Absent properties are null.")]
    public WordDocumentProperties GetProperties(
        [Description("Path of the .docx file")] string path) =>
        documents.GetProperties(path);

    [McpServerTool(Name = "word_file_set_properties", Destructive = true, Idempotent = true)]
    [Description("Update document metadata in a .docx file on disk. Only provided fields change; an empty " +
                 "string clears a built-in property. 'custom' is a map of name to string/number/boolean " +
                 "(null deletes the property). Creation/modification dates are managed by Word and cannot " +
                 "be set. Returns the resulting properties. Fails if the file is locked by Word.")]
    public WordDocumentProperties SetProperties(
        [Description("Path of the .docx file")] string path,
        [Description("Document title")] string? title = null,
        [Description("Document subject")] string? subject = null,
        [Description("Author name")] string? author = null,
        [Description("Keywords")] string? keywords = null,
        [Description("Description / comments")] string? description = null,
        [Description("Category")] string? category = null,
        [Description("Company name")] string? company = null,
        [Description("Manager name")] string? manager = null,
        [Description("Custom properties: name -> string/number/boolean; null deletes")] Dictionary<string, JsonElement>? custom = null) =>
        documents.SetProperties(path, new WordPropertiesSpec(title, subject, author, keywords, description,
            category, company, manager, custom));

    [McpServerTool(Name = "word_file_get_comments", ReadOnly = true, Idempotent = true)]
    [Description("List comments of a .docx file on disk anchored to top-level body paragraphs: id, " +
                 "paragraph index, char range (0-based, end exclusive), author, date (ISO 8601 UTC) and text. " +
                 "endParagraphIndex is the range's final paragraph (ranges may span paragraphs); " +
                 "charStart is -1 when the start anchor was deleted. The paragraph filter matches every " +
                 "paragraph the range spans. \\n in text separates comment paragraphs.")]
    public object GetComments(
        [Description("Path of the .docx file")] string path,
        [Description("Restrict to comments spanning this 1-based paragraph index (all when omitted)")] int? paragraphIndex = null) =>
        new { comments = documents.GetComments(path, paragraphIndex) };

    [McpServerTool(Name = "word_file_set_comment", Destructive = true, Idempotent = true)]
    [Description("Set, replace or delete a comment in a .docx file on disk. The comment anchors to a " +
                 "paragraph char range (charStart..charEnd, 0-based, end exclusive; default: whole paragraph; " +
                 "an empty paragraph anchors at 0..0). Non-empty text creates/replaces the comment on that " +
                 "range (author defaults to 'OfficeDotNetMCP'). Empty/absent text deletes the comment on that " +
                 "range; commentId deletes a specific comment by id (text must then be empty). Returns the " +
                 "comment id and whether a comment exists now. Fails if the file is locked by Word.")]
    public WordCommentResult SetComment(
        [Description("Path of the .docx file")] string path,
        [Description("1-based paragraph index to anchor the comment (required unless commentId is given)")] int? paragraphIndex = null,
        [Description("0-based first character of the anchor range (inclusive)")] int? charStart = null,
        [Description("0-based end of the anchor range (exclusive)")] int? charEnd = null,
        [Description("Comment text; empty or null deletes the comment on the range")] string? text = null,
        [Description("Comment author (default 'OfficeDotNetMCP')")] string? author = null,
        [Description("Delete the comment with this id (text must be empty)")] int? commentId = null) =>
        documents.SetComment(path, paragraphIndex, charStart, charEnd, text, author, commentId);
}
