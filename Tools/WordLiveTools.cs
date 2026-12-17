using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;
using OfficeDotNetMCP.Infrastructure.Word;

namespace OfficeDotNetMCP.Tools;

/// <summary>
/// Live-mode tools: work with documents open in Word via COM; changes are visible to the user
/// immediately. Documents are addressed by name or full path (see word_live_list_documents).
/// </summary>
[McpServerToolType]
public sealed class WordLiveTools(WordLiveService documents)
{
    [McpServerTool(Name = "word_live_read_text", ReadOnly = true, Idempotent = true)]
    [Description("Read paragraphs of a document open in Word: 1-based index, canonical style, current text. " +
                 "Paginated: startIndex + maxParagraphs; nextIndex is null when the end is reached. " +
                 "Table cell paragraphs are not counted. Line breaks inside a paragraph are returned as \\n.")]
    public Task<ReadTextResult> ReadText(
        [Description("Open document name or full path")] string document,
        [Description("1-based index of the first paragraph to read")] int startIndex = 1,
        [Description("Maximum paragraphs to return (1-1000)")] int maxParagraphs = 200,
        CancellationToken cancellationToken = default) =>
        documents.ReadTextAsync(document, startIndex, maxParagraphs, cancellationToken);

    [McpServerTool(Name = "word_live_get_structure", ReadOnly = true, Idempotent = true)]
    [Description("Get the structure of a document open in Word: headings (paragraph index, level 1-9, text), " +
                 "counts of tables, images (inline + floating) and sections, total paragraph count.")]
    public Task<DocumentStructure> GetStructure(
        [Description("Open document name or full path")] string document,
        CancellationToken cancellationToken = default) =>
        documents.GetStructureAsync(document, cancellationToken);

    [McpServerTool(Name = "word_live_insert_paragraphs", Idempotent = false)]
    [Description("Insert paragraphs into a document open in Word. position: append (end, default), before or " +
                 "after a 1-based paragraph index. All inserted paragraphs get the given canonical style " +
                 "(default Normal). pageBreakBefore starts the first inserted paragraph on a new page. " +
                 "\\n in text is a line break within the paragraph. The user sees changes immediately.")]
    public Task<InsertResult> InsertParagraphs(
        [Description("Open document name or full path")] string document,
        [Description("Paragraph texts to insert (at least one)")] string[] texts,
        [Description("Canonical style for all inserted paragraphs")] string? style = null,
        [Description("append | before | after")] string? position = null,
        [Description("1-based anchor paragraph index (required for before/after)")] int? index = null,
        [Description("Start the first inserted paragraph on a new page")] bool pageBreakBefore = false,
        CancellationToken cancellationToken = default) =>
        documents.InsertParagraphsAsync(document, texts, style, position, index, pageBreakBefore, cancellationToken);

    [McpServerTool(Name = "word_live_delete_paragraphs", Destructive = true, Idempotent = false)]
    [Description("Delete paragraphs startIndex..endIndex (1-based, inclusive) from a document open in Word. " +
                 "endIndex defaults to startIndex (single paragraph). Word keeps at least one empty paragraph.")]
    public Task<DeleteResult> DeleteParagraphs(
        [Description("Open document name or full path")] string document,
        [Description("1-based index of the first paragraph to delete")] int startIndex,
        [Description("1-based index of the last paragraph to delete (inclusive)")] int? endIndex = null,
        CancellationToken cancellationToken = default) =>
        documents.DeleteParagraphsAsync(document, startIndex, endIndex, cancellationToken);

    [McpServerTool(Name = "word_live_replace_text", Idempotent = false)]
    [Description("Replace text within paragraphs of a document open in Word (Range.Find, no wrap). Returns the " +
                 "replacement count and positions (paragraph index + character offset in the original paragraph " +
                 "text, before any replacements). matchCase/wholeWord optional; maxReplacements caps the total. " +
                 "Replacement preserves character formatting. " +
                 "find is matched literally like word_file_replace_text: Word '^' codes (^t, ^p) are not " +
                 "interpreted; use a real tab character to find tabs. find/replace must not contain line breaks; " +
                 "find is limited to 255 characters after escaping '^' (use word_file_replace_text for longer).")]
    public Task<ReplaceResult> ReplaceText(
        [Description("Open document name or full path")] string document,
        [Description("Text to find (non-empty, no line breaks)")] string find,
        [Description("Replacement text (empty string deletes the match)")] string replace,
        [Description("Case-sensitive search")] bool matchCase = false,
        [Description("Match whole words only")] bool wholeWord = false,
        [Description("Maximum total replacements")] int maxReplacements = 1000,
        CancellationToken cancellationToken = default) =>
        documents.ReplaceTextAsync(document, find, replace, matchCase, wholeWord, maxReplacements, cancellationToken);

    [McpServerTool(Name = "word_live_set_format", Idempotent = false)]
    [Description("Format a paragraph (1-based index) of a document open in Word. Only passed attributes change. " +
                 "Character attributes (bold/italic/underline/size/color/font) apply to charStart..charEnd " +
                 "(0-based, end exclusive; default: whole paragraph); color is hex RRGGBB, size in points. " +
                 "Paragraph attributes: alignment (left/center/right/justify), style (canonical name), " +
                 "spaceBefore/spaceAfter (points), lineSpacing (multiple, e.g. 1.5), list (bullet/number/none), " +
                 "keepWithNext (keep on the same page as the next paragraph), keepTogether (no page break inside). " +
                 "The user sees changes immediately.")]
    public Task<FormatResult> SetFormat(
        [Description("Open document name or full path")] string document,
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
        [Description("Keep all lines of the paragraph on one page")] bool? keepTogether = null,
        CancellationToken cancellationToken = default) =>
        documents.SetFormatAsync(document, paragraphIndex, charStart, charEnd,
            new WordFormatSpec(bold, italic, underline, size, color, font, alignment, style, spaceBefore, spaceAfter, lineSpacing, list, keepWithNext, keepTogether),
            cancellationToken);

    [McpServerTool(Name = "word_live_set_header_footer", Idempotent = false)]
    [Description("Set the default header or footer of a document open in Word (section 1). " +
                 "Replaces the whole header/footer content: text plus an optional PAGE number field " +
                 "(appended after a tab when text is non-empty). Empty text without pageNumber clears it.")]
    public Task<HeaderFooterResult> SetHeaderFooter(
        [Description("Open document name or full path")] string document,
        [Description("header | footer")] string part,
        [Description("Header/footer text")] string text = "",
        [Description("Append a page number field")] bool pageNumber = false,
        [Description("left | center | right | justify")] string? alignment = null,
        CancellationToken cancellationToken = default) =>
        documents.SetHeaderFooterAsync(document, part, text, pageNumber, alignment, cancellationToken);

    [McpServerTool(Name = "word_live_set_page_setup", Idempotent = false)]
    [Description("Set page setup of a document open in Word (section 1): orientation (portrait/landscape), " +
                 "paperSize (a4/a3/a5/letter/legal), margins in points. Only passed attributes change. " +
                 "Returns the effective page setup.")]
    public Task<PageSetupResult> SetPageSetup(
        [Description("Open document name or full path")] string document,
        [Description("portrait | landscape")] string? orientation = null,
        [Description("a4 | a3 | a5 | letter | legal")] string? paperSize = null,
        [Description("Top margin in points")] double? marginTop = null,
        [Description("Bottom margin in points")] double? marginBottom = null,
        [Description("Left margin in points")] double? marginLeft = null,
        [Description("Right margin in points")] double? marginRight = null,
        CancellationToken cancellationToken = default) =>
        documents.SetPageSetupAsync(document, new WordPageSetupSpec(orientation, paperSize, marginTop, marginBottom, marginLeft, marginRight),
            cancellationToken);

    [McpServerTool(Name = "word_live_create_table", Idempotent = false)]
    [Description("Insert a table into a document open in Word after a 1-based paragraph index " +
                 "(default: end of document). data is a rectangular array of rows of cell texts; " +
                 "\\n in a cell is a line break. hasHeader bolds the first row and repeats it on " +
                 "page breaks. style: grid (single 0.5pt borders, default) or none. Returns the " +
                 "1-based table index. The user sees changes immediately.")]
    public Task<CreateTableResult> CreateTable(
        [Description("Open document name or full path")] string document,
        [Description("Rectangular cell texts: rows of equal-length string arrays")] string[][] data,
        [Description("1-based paragraph index to insert after (default: end)")] int? paragraphIndex = null,
        [Description("Bold first row and repeat it as header on page breaks")] bool hasHeader = false,
        [Description("grid | none")] string? style = null,
        CancellationToken cancellationToken = default) =>
        documents.CreateTableAsync(document, data, paragraphIndex, hasHeader, style, cancellationToken);

    [McpServerTool(Name = "word_live_read_table", ReadOnly = true, Idempotent = true)]
    [Description("Read a table of a document open in Word by 1-based index. Returns physical " +
                 "cells per row (merged cells are not expanded into a logical grid). Line breaks " +
                 "inside a cell are returned as \\n.")]
    public Task<ReadTableResult> ReadTable(
        [Description("Open document name or full path")] string document,
        [Description("1-based table index")] int tableIndex,
        CancellationToken cancellationToken = default) =>
        documents.ReadTableAsync(document, tableIndex, cancellationToken);

    [McpServerTool(Name = "word_live_write_table", Idempotent = false)]
    [Description("Write to a table of a document open in Word. Exactly one operation: row+col+text " +
                 "(1-based, replaces the cell text; empty text clears it) or appendRows (rectangular " +
                 "rows with the table's column count). The user sees changes immediately.")]
    public Task<WriteTableResult> WriteTable(
        [Description("Open document name or full path")] string document,
        [Description("1-based table index")] int tableIndex,
        [Description("1-based row of the cell to write")] int? row = null,
        [Description("1-based column of the cell to write")] int? col = null,
        [Description("New cell text (may be empty to clear)")] string? text = null,
        [Description("Rows to append at the table end")] string[][]? appendRows = null,
        CancellationToken cancellationToken = default) =>
        documents.WriteTableAsync(document, tableIndex, row, col, text, appendRows, cancellationToken);

    [McpServerTool(Name = "word_live_insert_image", Idempotent = false)]
    [Description("Insert an image (png/jpeg/gif/bmp) into a document open in Word as a new inline " +
                 "paragraph after a 1-based paragraph index (default: end of document). " +
                 "width/height in points: one preserves the aspect ratio, none uses the natural " +
                 "size at 96 DPI. Returns the new paragraph index and effective size in points.")]
    public Task<InsertImageResult> InsertImage(
        [Description("Open document name or full path")] string document,
        [Description("Path of the image file (png/jpeg/gif/bmp)")] string imagePath,
        [Description("1-based paragraph index to insert after (default: end)")] int? paragraphIndex = null,
        [Description("Image width in points (max 1584)")] double? width = null,
        [Description("Image height in points (max 1584)")] double? height = null,
        CancellationToken cancellationToken = default) =>
        documents.InsertImageAsync(document, imagePath, paragraphIndex, width, height, cancellationToken);

    [McpServerTool(Name = "word_live_list_documents", ReadOnly = true, Idempotent = true)]
    [Description("List documents currently open in Word: name, full path and saved state. " +
                 "Returns an empty list when Word is not running.")]
    public Task<WordDocumentInfo[]> ListDocuments(CancellationToken cancellationToken = default) =>
        documents.ListDocumentsAsync(cancellationToken);

    [McpServerTool(Name = "word_live_create_document", Idempotent = false)]
    [Description("Create a NEW document in the real Word application (visible to the user); launches Word when needed. " +
                 "With path, saves it to disk as .docx immediately (fails if the file already exists); without path " +
                 "the document stays unsaved until word_live_save is called with a path. " +
                 "Seed paragraphs: {text, style}; style is a canonical name (Normal, Heading1..Heading9, Title, " +
                 "Subtitle, Quote, IntenseQuote, ListParagraph, Caption); defaults to Normal. " +
                 "Returns name, full path and saved state; use the name to address the document in other word_live_* tools.")]
    public Task<WordDocumentInfo> CreateDocument(
        [Description("Optional .docx path to save the new document to (must not exist)")] string? path = null,
        [Description("Initial paragraphs; defaults to a single empty paragraph")] ParagraphSeed[]? paragraphs = null,
        CancellationToken cancellationToken = default) =>
        documents.CreateDocumentAsync(path, paragraphs, cancellationToken);

    [McpServerTool(Name = "word_live_open_document", Idempotent = true)]
    [Description("Open a document file from disk in the real Word application (visible to the user), " +
                 "or return it if already open. Launches Word when needed. Requires installed Word.")]
    public Task<WordDocumentInfo> OpenDocument(
        [Description("Path of the document file on disk (.docx/.docm/.doc)")] string path,
        CancellationToken cancellationToken = default) =>
        documents.OpenDocumentAsync(path, cancellationToken);

    [McpServerTool(Name = "word_live_save", Idempotent = true)]
    [Description("Save a document open in Word to its file on disk. With path, saves the document to a new .docx " +
                 "file (save-as; the target must not exist) — required for documents that were never saved.")]
    public async Task<object> Save(
        [Description("Open document name or full path")] string document,
        [Description("Optional new .docx path to save to (save-as; must not exist)")] string? path = null,
        CancellationToken cancellationToken = default)
    {
        await documents.SaveAsync(document, path, cancellationToken);
        if (path is null)
        {
            return new { document, saved = true };
        }

        return new { document, saved = true, path };
    }

    [McpServerTool(Name = "word_live_close_document", Destructive = true, Idempotent = false)]
    [Description("Close a document in Word. Unsaved changes are discarded unless saveChanges is true. " +
                 "Closing the last open document also quits Word when the server launched it; " +
                 "a Word instance the user opened themselves is left running.")]
    public async Task<object> CloseDocument(
        [Description("Open document name or full path")] string document,
        [Description("Save changes before closing (default false)")] bool saveChanges = false,
        CancellationToken cancellationToken = default)
    {
        await documents.CloseDocumentAsync(document, saveChanges, cancellationToken);
        return new { document, closed = true };
    }

    [McpServerTool(Name = "word_live_export_pdf", Destructive = false, Idempotent = false)]
    [Description("Export a document open in Word to a PDF file. Fails if the target file already " +
                 "exists. Returns the PDF path and page count.")]
    public Task<ExportPdfResult> ExportPdf(
        [Description("Open document name or full path")] string document,
        [Description("Target PDF file path (must not exist)")] string path,
        CancellationToken cancellationToken = default) =>
        documents.ExportPdfAsync(document, path, cancellationToken);

    [McpServerTool(Name = "word_live_update_toc", Destructive = false, Idempotent = true)]
    [Description("Update all tables of contents and fields in the main story of a document open in Word. " +
                 "With insertIfMissing=true a TOC (heading levels 1-3) is inserted at the document start " +
                 "when none exists; without it a missing TOC is an error. Returns TOC count, whether one " +
                 "was inserted, and the number of fields updated.")]
    public Task<UpdateTocResult> UpdateToc(
        [Description("Open document name or full path")] string document,
        [Description("Insert a TOC at the document start when none exists (default false)")] bool insertIfMissing = false,
        CancellationToken cancellationToken = default) =>
        documents.UpdateTocAsync(document, insertIfMissing, cancellationToken);

    [McpServerTool(Name = "word_live_get_properties", ReadOnly = true, Idempotent = true)]
    [Description("Read metadata of a document open in Word: title, subject, author, keywords, description, " +
                 "category, company, manager, lastModifiedBy, created/modified (read-only ISO 8601 UTC) and " +
                 "custom properties. Custom values are string/number/boolean; date-valued custom properties " +
                 "are returned as ISO 8601 strings. Unset properties are null.")]
    public Task<WordDocumentProperties> GetProperties(
        [Description("Open document name or full path")] string document,
        CancellationToken cancellationToken = default) =>
        documents.GetPropertiesAsync(document, cancellationToken);

    [McpServerTool(Name = "word_live_set_properties", Destructive = true, Idempotent = true)]
    [Description("Update metadata of a document open in Word. Only provided fields change; an empty string " +
                 "clears a built-in property. 'custom' is a map of name to string/number/boolean (null deletes " +
                 "the property). Creation/modification dates are managed by Word on save and cannot be set. " +
                 "Note: Word's 'remove personal information on save' setting may discard these values. " +
                 "Returns the resulting properties.")]
    public Task<WordDocumentProperties> SetProperties(
        [Description("Open document name or full path")] string document,
        [Description("Document title")] string? title = null,
        [Description("Document subject")] string? subject = null,
        [Description("Author name")] string? author = null,
        [Description("Keywords")] string? keywords = null,
        [Description("Description / comments")] string? description = null,
        [Description("Category")] string? category = null,
        [Description("Company name")] string? company = null,
        [Description("Manager name")] string? manager = null,
        [Description("Custom properties: name -> string/number/boolean; null deletes")] Dictionary<string, JsonElement>? custom = null,
        CancellationToken cancellationToken = default) =>
        documents.SetPropertiesAsync(document, new WordPropertiesSpec(title, subject, author, keywords, description,
            category, company, manager, custom), cancellationToken);

    [McpServerTool(Name = "word_live_get_comments", ReadOnly = true, Idempotent = true)]
    [Description("List comments of a document open in Word anchored to top-level body paragraphs: id " +
                 "(1-based Comments index), paragraph index, char range (0-based, end exclusive), author, " +
                 "date (ISO 8601 UTC) and text. Optionally restrict to one paragraph.")]
    public async Task<object> GetComments(
        [Description("Open document name or full path")] string document,
        [Description("Restrict to this 1-based paragraph index (all when omitted)")] int? paragraphIndex = null,
        CancellationToken cancellationToken = default) =>
        new { comments = await documents.GetCommentsAsync(document, paragraphIndex, cancellationToken) };

    [McpServerTool(Name = "word_live_set_comment", Destructive = true, Idempotent = false)]
    [Description("Set, replace or delete a comment in a document open in Word. The comment anchors to a " +
                 "paragraph char range (charStart..charEnd, 0-based, end exclusive; default: whole paragraph; " +
                 "an empty paragraph anchors at 0..0). Non-empty text creates/replaces the comment on that " +
                 "range (author defaults to the current Word user). Empty/absent text deletes the comment on " +
                 "that range; commentId deletes a specific comment by id (text must then be empty). Live ids " +
                 "are positional (Comment.Index) and shift when comments change: read get_comments immediately " +
                 "before deleting by id. Returns the comment id and whether a comment exists now.")]
    public Task<WordCommentResult> SetComment(
        [Description("Open document name or full path")] string document,
        [Description("1-based paragraph index to anchor the comment (required unless commentId is given)")] int? paragraphIndex = null,
        [Description("0-based first character of the anchor range (inclusive)")] int? charStart = null,
        [Description("0-based end of the anchor range (exclusive)")] int? charEnd = null,
        [Description("Comment text; empty or null deletes the comment on the range")] string? text = null,
        [Description("Comment author (defaults to the current Word user name)")] string? author = null,
        [Description("Delete the comment with this id from a fresh get_comments (text must be empty)")] int? commentId = null,
        CancellationToken cancellationToken = default) =>
        documents.SetCommentAsync(document, paragraphIndex, charStart, charEnd, text, author, commentId, cancellationToken);
}
