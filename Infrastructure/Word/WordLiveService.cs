using OfficeDotNetMCP.Infrastructure.Com;
using OfficeDotNetMCP.Infrastructure.Io;
using OfficeDotNetMCP.Infrastructure.Office;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Xml.Linq;
using WordDocument = Microsoft.Office.Interop.Word.Document;
using WordParagraph = Microsoft.Office.Interop.Word.Paragraph;
using WordRange = Microsoft.Office.Interop.Word.Range;
using WordStyle = Microsoft.Office.Interop.Word.Style;
using WordComment = Microsoft.Office.Interop.Word.Comment;
using Microsoft.Office.Interop.Word;
using Task = System.Threading.Tasks.Task;

namespace OfficeDotNetMCP.Infrastructure.Word;

/// <summary>
/// Live-mode Word operations via COM Interop on open documents: changes are shown to the
/// user immediately. Every COM call runs on the STA dispatcher and every acquired RCW is
/// released before returning. Paragraph indices count top-level main-story paragraphs only
/// (table cell paragraphs are skipped, matching word_file_*).
/// </summary>
public sealed class WordLiveService(ComDispatcher com, WordAppManager apps, PathGuard paths)
{
    // Localized style NameLocal -> canonical name; built once per server lifetime.
    private Dictionary<string, string>? _styleNameMap;

    public Task<ReadTextResult> ReadTextAsync(string document, int startIndex = 1, int maxParagraphs = 200,
        CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var doc = AcquireDocument(document);
            var paras = GetTopLevelParagraphs(doc);
            try
            {
                WordValidation.ValidatePage(startIndex, maxParagraphs, paras.Count);
                var take = Math.Min(maxParagraphs, Math.Max(0, paras.Count - startIndex + 1));
                var slice = new ParagraphInfo[take];
                for (var k = 0; k < take; k++)
                {
                    var rng = paras[startIndex - 1 + k].Range;
                    try
                    {
                        slice[k] = new ParagraphInfo(startIndex + k, ReadStyle(doc, rng), NormalizeText(rng.Text));
                    }
                    finally
                    {
                        ComRelease.Release(rng);
                    }
                }

                int? next = startIndex + take <= paras.Count ? startIndex + take : null;
                return new ReadTextResult(paras.Count, startIndex, slice, next);
            }
            finally
            {
                ReleaseAll(paras);
                ComRelease.Release(doc);
            }
        }, cancellationToken);

    public Task<DocumentStructure> GetStructureAsync(string document, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var doc = AcquireDocument(document);
            var paras = GetTopLevelParagraphs(doc);
            try
            {
                var headings = new List<HeadingInfo>();
                for (var i = 0; i < paras.Count; i++)
                {
                    var rng = paras[i].Range;
                    try
                    {
                        var style = ReadStyle(doc, rng);
                        var level = WordStyles.HeadingLevel(style);
                        if (level > 0)
                        {
                            headings.Add(new HeadingInfo(i + 1, level, NormalizeText(rng.Text)));
                        }
                    }
                    finally
                    {
                        ComRelease.Release(rng);
                    }
                }

                return new DocumentStructure(
                    paras.Count,
                    [.. headings],
                    CountCollection(doc.Tables),
                    CountCollection(doc.InlineShapes) + CountCollection(doc.Shapes),
                    CountCollection(doc.Sections));
            }
            finally
            {
                ReleaseAll(paras);
                ComRelease.Release(doc);
            }
        }, cancellationToken);

    public Task<InsertResult> InsertParagraphsAsync(string document, string[] texts, string? style = null,
        string? position = null, int? index = null, bool pageBreakBefore = false,
        CancellationToken cancellationToken = default)
    {
        var pos = WordValidation.NormalizePosition(position);
        var entry = WordStyles.Resolve(style);
        return com.InvokeAsync(() =>
        {
            var doc = AcquireDocument(document);
            try
            {
                var total = CountTopLevel(doc);
                WordValidation.ValidateInsert(texts, pos, index, total);
                var firstIndex = pos == "before" ? index!.Value : pos == "after" ? index!.Value + 1 : total + 1;

                for (var k = 0; k < texts.Length; k++)
                {
                    // Re-enumerate after each insert: the paragraph list changes, and '\v'
                    // keeps multi-line text inside a single paragraph (manual line break).
                    var paras = GetTopLevelParagraphs(doc);
                    try
                    {
                        var text = (texts[k] ?? "").Replace("\n", "\v");
                        if (pos == "before")
                        {
                            var anchor = paras[index!.Value + k - 1];
                            var rng = anchor.Range;
                            try { rng.InsertBefore(text + "\r"); }
                            finally { ComRelease.Release(rng); }
                        }
                        else
                        {
                            var anchorIndex = pos == "after" ? index!.Value + k : paras.Count;
                            var anchor = paras[anchorIndex - 1];
                            var rng = anchor.Range;
                            try
                            {
                                if (anchorIndex == paras.Count)
                                {
                                    // Word keeps the final paragraph mark last: InsertAfter on the
                                    // final paragraph would merge text into it. Insert "\r" + text
                                    // just before the final mark to create a new last paragraph.
                                    rng.Start = rng.End - 1;
                                    rng.End = rng.Start;
                                    rng.InsertBefore("\r" + text);
                                }
                                else
                                {
                                    rng.InsertAfter(text + "\r");
                                }
                            }
                            finally
                            {
                                ComRelease.Release(rng);
                            }
                        }
                    }
                    finally
                    {
                        ReleaseAll(paras);
                    }
                }

                var final = GetTopLevelParagraphs(doc);
                try
                {
                    for (var j = 0; j < texts.Length; j++)
                    {
                        var rng = final[firstIndex - 1 + j].Range;
                        try
                        {
                            // Inserted text inherits the anchor's formatting - always set the
                            // requested style explicitly (Normal by default).
                            object styleValue = entry.Builtin;
                            rng.set_Style(ref styleValue);
                            if (j == 0 && pageBreakBefore)
                            {
                                var format = rng.ParagraphFormat;
                                try { format.PageBreakBefore = 1; }
                                finally { ComRelease.Release(format); }
                            }
                        }
                        finally
                        {
                            ComRelease.Release(rng);
                        }
                    }

                    return new InsertResult(texts.Length, firstIndex, final.Count);
                }
                finally
                {
                    ReleaseAll(final);
                }
            }
            finally
            {
                ComRelease.Release(doc);
            }
        }, cancellationToken);
    }

    public Task<DeleteResult> DeleteParagraphsAsync(string document, int startIndex, int? endIndex = null,
        CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var end = endIndex ?? startIndex;
            var doc = AcquireDocument(document);
            try
            {
                var paras = GetTopLevelParagraphs(doc);
                int start, stop;
                try
                {
                    WordValidation.ValidateDelete(startIndex, end, paras.Count);
                    var first = paras[startIndex - 1].Range;
                    var last = paras[end - 1].Range;
                    try
                    {
                        start = first.Start;
                        stop = last.End;
                    }
                    finally
                    {
                        ComRelease.Release(first, last);
                    }
                }
                finally
                {
                    ReleaseAll(paras);
                }

                var rng = doc.Range(start, stop);
                try { rng.Delete(); }
                finally { ComRelease.Release(rng); }

                return new DeleteResult(end - startIndex + 1, CountTopLevel(doc));
            }
            finally
            {
                ComRelease.Release(doc);
            }
        }, cancellationToken);

    public Task<ReplaceResult> ReplaceTextAsync(string document, string find, string replace,
        bool matchCase = false, bool wholeWord = false, int maxReplacements = 1000,
        CancellationToken cancellationToken = default)
    {
        WordValidation.ValidateReplace(find, replace, maxReplacements);
        return com.InvokeAsync(() =>
        {
            var doc = AcquireDocument(document);
            var paras = GetTopLevelParagraphs(doc);
            try
            {
                var matches = new List<ReplaceMatch>();
                for (var i = 0; i < paras.Count && matches.Count < maxReplacements; i++)
                {
                    // Word ranges are live: Start/End track edits, so the paragraph list
                    // collected once stays valid while replacements shift offsets.
                    var baseline = paras[i].Range;
                    var rng = paras[i].Range;
                    try
                    {
                        while (matches.Count < maxReplacements)
                        {
                            var finder = rng.Find;
                            bool found;
                            try
                            {
                                finder.ClearFormatting();
                                found = finder.Execute(
                                    FindText: find,
                                    MatchCase: matchCase,
                                    MatchWholeWord: wholeWord,
                                    Forward: true,
                                    Wrap: WdFindWrap.wdFindStop);
                            }
                            finally
                            {
                                ComRelease.Release(finder);
                            }

                            if (!found)
                            {
                                break;
                            }

                            matches.Add(new ReplaceMatch(i + 1, rng.Start - baseline.Start));
                            // Literal replacement: Find+Replace would morph the replacement's
                            // case to the found text ("Кот" -> "Пёс"); assigning Text does not.
                            rng.Text = replace;
                            if (matches.Count >= maxReplacements)
                            {
                                break;
                            }

                            // Continue strictly after the replacement (wdFindStop prevents wrap).
                            rng.Collapse(WdCollapseDirection.wdCollapseEnd);
                            rng.End = baseline.End;
                            if (rng.Start >= rng.End)
                            {
                                break;
                            }
                        }
                    }
                    finally
                    {
                        ComRelease.Release(rng, baseline);
                    }
                }

                return new ReplaceResult(matches.Count, [.. matches]);
            }
            finally
            {
                ReleaseAll(paras);
                ComRelease.Release(doc);
            }
        }, cancellationToken);
    }

    private WordDocument AcquireDocument(string nameOrPath)
    {
        var app = apps.TryGetRunningApplication() ?? throw OfficeMcpException.WordNotRunning();
        var documents = app.Documents;
        try
        {
            for (var i = 1; i <= documents.Count; i++)
            {
                var doc = documents[i];
                if (string.Equals(doc.FullName, nameOrPath, StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(doc.Name, nameOrPath, StringComparison.OrdinalIgnoreCase))
                {
                    return doc;
                }

                ComRelease.Release(doc);
            }

            throw OfficeMcpException.DocumentNotOpen(nameOrPath);
        }
        finally
        {
            ComRelease.Release(documents);
        }
    }

    // -----------------------------------------------------------------------
    // Stage 4.4: document lifecycle, PDF export, table of contents
    // -----------------------------------------------------------------------

    public Task<WordDocumentInfo[]> ListDocumentsAsync(CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var app = apps.TryGetRunningApplication();
            if (app is null)
            {
                return Array.Empty<WordDocumentInfo>();
            }

            var result = new List<WordDocumentInfo>();
            var documents = app.Documents;
            try
            {
                for (var i = 1; i <= documents.Count; i++)
                {
                    var doc = documents[i];
                    try
                    {
                        result.Add(DescribeDocument(doc));
                    }
                    finally
                    {
                        ComRelease.Release(doc);
                    }
                }
            }
            finally
            {
                ComRelease.Release(documents);
            }

            return result.ToArray();
        }, cancellationToken);

    public Task<WordDocumentInfo> OpenDocumentAsync(string path, CancellationToken cancellationToken = default)
    {
        var full = paths.ValidateFilePath(path);
        if (!File.Exists(full))
        {
            throw OfficeMcpException.WordFileNotFound(full);
        }

        return com.InvokeAsync(() =>
        {
            var app = apps.GetOrCreateApplication();
            var documents = app.Documents;
            WordDocument? doc = null;
            try
            {
                for (var i = 1; i <= documents.Count; i++)
                {
                    var candidate = documents[i];
                    if (string.Equals(candidate.FullName, full, StringComparison.OrdinalIgnoreCase))
                    {
                        doc = candidate;
                        break;
                    }

                    ComRelease.Release(candidate);
                }

                doc ??= documents.Open(full);
                return DescribeDocument(doc);
            }
            finally
            {
                ComRelease.Release(doc, documents);
            }
        }, cancellationToken);
    }

    public Task SaveAsync(string document, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var doc = AcquireDocument(document);
            try
            {
                if (string.IsNullOrEmpty(doc.Path))
                {
                    throw OfficeMcpException.DocumentNeverSaved(doc.Name);
                }

                doc.Save();
            }
            finally
            {
                ComRelease.Release(doc);
            }
        }, cancellationToken);

    public Task CloseDocumentAsync(string document, bool saveChanges = false, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var doc = AcquireDocument(document);
            try
            {
                doc.Close(saveChanges ? WdSaveOptions.wdSaveChanges : WdSaveOptions.wdDoNotSaveChanges);
            }
            finally
            {
                ComRelease.Release(doc);
            }
        }, cancellationToken);

    public Task<ExportPdfResult> ExportPdfAsync(string document, string path, CancellationToken cancellationToken = default)
    {
        var full = paths.ValidateFilePath(path);
        if (File.Exists(full))
        {
            throw OfficeMcpException.WordFileAlreadyExists(full);
        }

        return com.InvokeAsync(() =>
        {
            var doc = AcquireDocument(document);
            try
            {
                doc.ExportAsFixedFormat(full, WdExportFormat.wdExportFormatPDF);
                var pages = doc.ComputeStatistics(WdStatistic.wdStatisticPages);
                return new ExportPdfResult(full, pages);
            }
            finally
            {
                ComRelease.Release(doc);
            }
        }, cancellationToken);
    }

    public Task<UpdateTocResult> UpdateTocAsync(string document, bool insertIfMissing = false,
        CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var doc = AcquireDocument(document);
            var tocs = doc.TablesOfContents;
            try
            {
                var inserted = false;
                if (tocs.Count == 0)
                {
                    if (!insertIfMissing)
                    {
                        throw OfficeMcpException.InvalidData(
                            "в документе нет оглавления; передайте insertIfMissing=true, чтобы вставить его в начало документа");
                    }

                    var rng = doc.Range(0, 0);
                    try
                    {
                        tocs.Add(rng, UseHeadingStyles: true, UpperHeadingLevel: 1, LowerHeadingLevel: 3);
                    }
                    finally
                    {
                        ComRelease.Release(rng);
                    }

                    inserted = true;
                }

                for (var i = 1; i <= tocs.Count; i++)
                {
                    var toc = tocs[i];
                    try
                    {
                        toc.Update();
                    }
                    finally
                    {
                        ComRelease.Release(toc);
                    }
                }

                var fields = doc.Fields;
                int fieldsUpdated;
                try
                {
                    fieldsUpdated = fields.Count;
                    fields.Update();
                }
                finally
                {
                    ComRelease.Release(fields);
                }

                return new UpdateTocResult(tocs.Count, inserted, fieldsUpdated);
            }
            finally
            {
                ComRelease.Release(tocs, doc);
            }
        }, cancellationToken);

    private static WordDocumentInfo DescribeDocument(WordDocument doc) =>
        new(doc.Name, doc.FullName, doc.Saved);

    // -----------------------------------------------------------------------
    // Stage 4.5: metadata and comments
    // -----------------------------------------------------------------------

    // WdBuiltinProperties indices are locale-independent and shared across Office apps.
    private const int PropTitle = 1;
    private const int PropSubject = 2;
    private const int PropAuthor = 3;
    private const int PropKeywords = 4;
    private const int PropComments = 5;
    private const int PropLastAuthor = 7;
    private const int PropCreated = 11;
    private const int PropModified = 12;
    private const int PropCategory = 18;
    private const int PropManager = 20;
    private const int PropCompany = 21;

    public Task<WordDocumentProperties> GetPropertiesAsync(string document, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var doc = AcquireDocument(document);
            try
            {
                return ReadLiveProperties(doc);
            }
            finally
            {
                ComRelease.Release(doc);
            }
        }, cancellationToken);

    public Task<WordDocumentProperties> SetPropertiesAsync(string document, WordPropertiesSpec spec, CancellationToken cancellationToken = default)
    {
        if (spec.Custom is not null)
        {
            foreach (var name in spec.Custom.Keys)
            {
                DocumentPropertyValues.ValidateName(name);
            }
        }

        return com.InvokeAsync(() =>
        {
            var doc = AcquireDocument(document);
            try
            {
                dynamic d = doc;
                dynamic builtin = d.BuiltinDocumentProperties;
                try
                {
                    SetBuiltin(builtin, PropTitle, spec.Title);
                    SetBuiltin(builtin, PropSubject, spec.Subject);
                    SetBuiltin(builtin, PropAuthor, spec.Author);
                    SetBuiltin(builtin, PropKeywords, spec.Keywords);
                    SetBuiltin(builtin, PropComments, spec.Description);
                    SetBuiltin(builtin, PropCategory, spec.Category);
                    SetBuiltin(builtin, PropManager, spec.Manager);
                    SetBuiltin(builtin, PropCompany, spec.Company);
                }
                finally
                {
                    Marshal.ReleaseComObject((object)builtin);
                }

                if (spec.Custom is { Count: > 0 })
                {
                    dynamic custom = d.CustomDocumentProperties;
                    try
                    {
                        foreach (var (name, value) in spec.Custom)
                        {
                            SetLiveCustom(custom, name, value);
                        }
                    }
                    finally
                    {
                        Marshal.ReleaseComObject((object)custom);
                    }
                }

                return ReadLiveProperties(doc);
            }
            finally
            {
                ComRelease.Release(doc);
            }
        }, cancellationToken);
    }

    private static WordDocumentProperties ReadLiveProperties(WordDocument doc)
    {
        string? title, subject, author, keywords, description, category, manager, company, lastModifiedBy, created, modified;
        dynamic d = doc;
        dynamic builtin = d.BuiltinDocumentProperties;
        try
        {
            title = ReadBuiltinString(builtin, PropTitle);
            subject = ReadBuiltinString(builtin, PropSubject);
            author = ReadBuiltinString(builtin, PropAuthor);
            keywords = ReadBuiltinString(builtin, PropKeywords);
            description = ReadBuiltinString(builtin, PropComments);
            category = ReadBuiltinString(builtin, PropCategory);
            manager = ReadBuiltinString(builtin, PropManager);
            company = ReadBuiltinString(builtin, PropCompany);
            lastModifiedBy = ReadBuiltinString(builtin, PropLastAuthor);
            created = ReadBuiltinDate(builtin, PropCreated);
            modified = ReadBuiltinDate(builtin, PropModified);
        }
        finally
        {
            Marshal.ReleaseComObject((object)builtin);
        }

        var custom = new Dictionary<string, object?>();
        dynamic cd = d.CustomDocumentProperties;
        try
        {
            int count = cd.Count;
            for (var i = 1; i <= count; i++)
            {
                dynamic property = cd[i];
                try
                {
                    custom[(string)property.Name] = DocumentPropertyValues.NormalizeRead((object?)property.Value);
                }
                finally
                {
                    Marshal.ReleaseComObject((object)property);
                }
            }
        }
        finally
        {
            Marshal.ReleaseComObject((object)cd);
        }

        return new WordDocumentProperties(title, subject, author, keywords, description, category,
            company, manager, lastModifiedBy, created, modified, custom);
    }

    private static string? ReadBuiltinString(dynamic props, int index)
    {
        dynamic property = props[index];
        try
        {
            return DocumentPropertyValues.NormalizeString(property.Value as string);
        }
        catch (COMException)
        {
            return null;
        }
        finally
        {
            Marshal.ReleaseComObject((object)property);
        }
    }

    private static string? ReadBuiltinDate(dynamic props, int index)
    {
        dynamic property = props[index];
        try
        {
            return property.Value is DateTime date ? DocumentPropertyValues.ToIso(date) : null;
        }
        catch (COMException)
        {
            return null;
        }
        finally
        {
            Marshal.ReleaseComObject((object)property);
        }
    }

    private static void SetBuiltin(dynamic props, int index, string? value)
    {
        if (value is null)
        {
            return;
        }

        dynamic property = props[index];
        try
        {
            property.Value = value;
        }
        finally
        {
            Marshal.ReleaseComObject((object)property);
        }
    }

    private static void SetLiveCustom(dynamic cd, string name, JsonElement jsonValue)
    {
        var value = DocumentPropertyValues.FromJson(name, jsonValue);

        dynamic? existing = null;
        try
        {
            existing = cd[name];
        }
        catch (ArgumentException)
        {
            // Missing custom property: Item throws instead of returning null.
        }

        if (existing is not null)
        {
            try
            {
                // Assigning a value of a different type throws DISP_E_TYPEMISMATCH,
                // so updates always go through delete + re-add.
                existing.Delete();
            }
            finally
            {
                Marshal.ReleaseComObject((object)existing);
            }
        }

        if (value is not null)
        {
            var typeCode = value switch
            {
                string => 4,   // msoPropertyTypeString
                bool => 2,     // msoPropertyTypeBoolean
                int => 1,      // msoPropertyTypeNumber
                double => 5,   // msoPropertyTypeFloat
                _ => throw OfficeMcpException.InvalidData("неподдерживаемый тип свойства"),
            };
            cd.Add(name, false, typeCode, value);
        }
    }

    public Task<WordCommentInfo[]> GetCommentsAsync(string document, int? paragraphIndex = null, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var doc = AcquireDocument(document);
            var paras = GetTopLevelParagraphs(doc);
            try
            {
                WordValidation.ValidateAnchorParagraph(paragraphIndex, paras.Count);
                var ranges = new List<(int Start, int End)>();
                foreach (var p in paras)
                {
                    var r = p.Range;
                    ranges.Add((r.Start, r.End));
                    ComRelease.Release(r);
                }

                var comments = doc.Comments;
                try
                {
                    var result = new List<WordCommentInfo>();
                    for (var i = 1; i <= comments.Count; i++)
                    {
                        var comment = comments[i];
                        WordRange? scope = null;
                        WordRange? crng = null;
                        try
                        {
                            scope = comment.Scope;
                            var k = FindParagraph(ranges, scope.Start);
                            if (k < 0)
                            {
                                continue; // anchored outside top-level body paragraphs (table/header)
                            }
                            var idx = k + 1;
                            if (paragraphIndex is not null && idx != paragraphIndex)
                            {
                                continue;
                            }

                            var paraStart = ranges[k].Start;
                            var paraEnd = ranges[k].End;
                            var cs = CleanOffset(doc, paraStart, scope.Start);
                            var ce = CleanOffset(doc, paraStart, Math.Min(scope.End, paraEnd));
                            if (ce < cs)
                            {
                                ce = cs;
                            }

                            crng = comment.Range;
                            var text = NormalizeCommentText(crng.Text);
                            var date = comment.Date is DateTime d ? DocumentPropertyValues.ToIso(d) : null;
                            result.Add(new WordCommentInfo(comment.Index, idx, cs, ce, comment.Author, date, text));
                        }
                        finally
                        {
                            ComRelease.Release(scope, crng, comment);
                        }
                    }
                    return result.ToArray();
                }
                finally
                {
                    ComRelease.Release(comments);
                }
            }
            finally
            {
                ReleaseAll(paras);
                ComRelease.Release(doc);
            }
        }, cancellationToken);

    public Task<WordCommentResult> SetCommentAsync(string document, int? paragraphIndex, int? charStart, int? charEnd,
        string? text, string? author = null, int? commentId = null, CancellationToken cancellationToken = default)
    {
        WordValidation.ValidateCommentSpec(paragraphIndex, text, commentId);
        return com.InvokeAsync(() =>
        {
            var doc = AcquireDocument(document);
            try
            {
                if (commentId is { } deleteId)
                {
                    DeleteLiveCommentById(doc, deleteId);
                    return new WordCommentResult(null, false);
                }

                var paras = GetTopLevelParagraphs(doc);
                try
                {
                    WordValidation.ValidateAnchorParagraph(paragraphIndex, paras.Count);
                    var para = paras[paragraphIndex!.Value - 1];
                    var prng = para.Range;
                    try
                    {
                        // Word counts comment reference marks as Range positions but excludes them from
                        // Range.Text, so the true text length comes from the text, not End - Start - 1.
                        var textLength = NormalizeText(prng.Text).Length;
                        var start = charStart ?? 0;
                        var end = charEnd ?? textLength;
                        WordValidation.ValidateCommentRange(start, end, textLength);

                        RemoveLiveCommentsOnAnchor(doc, prng.Start, prng.End, start, end);
                        if (string.IsNullOrEmpty(text))
                        {
                            return new WordCommentResult(null, false);
                        }

                        // Removing comments drops their reference marks and shifts positions: re-read the
                        // paragraph range and map clean char offsets to absolute positions around the marks.
                        var prng2 = para.Range;
                        try
                        {
                            var marks = CommentMarkPositions(doc, prng2.Start, prng2.End);
                            var absStart = CleanToAbsolute(prng2.Start, start, marks, true);
                            var absEnd = CleanToAbsolute(prng2.Start, end, marks, false);
                            // An empty paragraph has only a paragraph mark; anchor the comment on it
                            // (a collapsed range creates no comment in Word).
                            if (textLength == 0)
                            {
                                absStart = prng2.Start;
                                absEnd = prng2.End;
                            }
                            var rng = doc.Range(absStart, absEnd);
                            try
                            {
                                var comments = doc.Comments;
                                try
                                {
                                    object textArg = text!;
                                    var added = comments.Add(rng, ref textArg);
                                    try
                                    {
                                        // Word caches the user name for new comments; Author is settable here.
                                        if (!string.IsNullOrEmpty(author))
                                        {
                                            added.Author = author!;
                                        }
                                        return new WordCommentResult(added.Index, true);
                                    }
                                    finally
                                    {
                                        ComRelease.Release(added);
                                    }
                                }
                                finally
                                {
                                    ComRelease.Release(comments);
                                }
                            }
                            finally
                            {
                                ComRelease.Release(rng);
                            }
                        }
                        finally
                        {
                            ComRelease.Release(prng2);
                        }
                    }
                    finally
                    {
                        ComRelease.Release(prng);
                    }
                }
                finally
                {
                    ReleaseAll(paras);
                }
            }
            finally
            {
                ComRelease.Release(doc);
            }
        }, cancellationToken);
    }

    private static int FindParagraph(List<(int Start, int End)> ranges, int pos)
    {
        for (var k = 0; k < ranges.Count; k++)
        {
            if (pos >= ranges[k].Start && pos < ranges[k].End)
            {
                return k;
            }
        }
        return -1;
    }

    /// <summary>Number of text characters between two absolute positions. Range.Text excludes comment
    /// reference marks, so this yields a mark-independent ("clean") char offset.</summary>
    private static int CleanOffset(WordDocument doc, int from, int to)
    {
        if (to <= from)
        {
            return 0;
        }
        var r = doc.Range(from, to);
        try
        {
            return NormalizeText(r.Text).Length;
        }
        finally
        {
            ComRelease.Release(r);
        }
    }

    private static string NormalizeCommentText(string text) =>
        text.Replace('\v', '\n').Replace('\r', '\n').TrimEnd('\n');

    /// <summary>Absolute positions of comment reference marks (each sits at its comment's Scope.End)
    /// within one paragraph.</summary>
    private static List<int> CommentMarkPositions(WordDocument doc, int paraStart, int paraEnd)
    {
        var marks = new List<int>();
        var comments = doc.Comments;
        try
        {
            for (var i = 1; i <= comments.Count; i++)
            {
                var c = comments[i];
                WordRange? scope = null;
                try
                {
                    scope = c.Scope;
                    if (scope.Start >= paraStart && scope.Start < paraEnd)
                    {
                        marks.Add(scope.End);
                    }
                }
                finally
                {
                    ComRelease.Release(scope, c);
                }
            }
        }
        finally
        {
            ComRelease.Release(comments);
        }
        marks.Sort();
        return marks;
    }

    /// <summary>Maps a clean char offset to an absolute Word position, stepping over reference marks.
    /// For a range start, trailing marks at the position are skipped; for a range end they are kept.</summary>
    private static int CleanToAbsolute(int paraStart, int cleanOffset, List<int> marks, bool skipTrailingMarks)
    {
        var markSet = new HashSet<int>(marks);
        var abs = paraStart;
        var seen = 0;
        while (seen < cleanOffset)
        {
            if (markSet.Contains(abs))
            {
                abs++;
            }
            else
            {
                abs++;
                seen++;
            }
        }
        if (skipTrailingMarks)
        {
            while (markSet.Contains(abs))
            {
                abs++;
            }
        }
        return abs;
    }

    private static void RemoveLiveCommentsOnAnchor(WordDocument doc, int paraStart, int paraEnd, int start, int end)
    {
        var comments = doc.Comments;
        try
        {
            for (var i = comments.Count; i >= 1; i--)
            {
                var comment = comments[i];
                WordRange? scope = null;
                try
                {
                    scope = comment.Scope;
                    if (scope.Start < paraStart || scope.Start >= paraEnd)
                    {
                        continue;
                    }
                    var cs = CleanOffset(doc, paraStart, scope.Start);
                    var ce = CleanOffset(doc, paraStart, Math.Min(scope.End, paraEnd));
                    if (ce < cs)
                    {
                        ce = cs;
                    }
                    if (cs == start && ce == end)
                    {
                        comment.Delete();
                    }
                }
                finally
                {
                    ComRelease.Release(scope, comment);
                }
            }
        }
        finally
        {
            ComRelease.Release(comments);
        }
    }

    private static void DeleteLiveCommentById(WordDocument doc, int id)
    {
        var comments = doc.Comments;
        try
        {
            for (var i = 1; i <= comments.Count; i++)
            {
                var comment = comments[i];
                try
                {
                    if (comment.Index == id)
                    {
                        comment.Delete();
                        return;
                    }
                }
                finally
                {
                    ComRelease.Release(comment);
                }
            }
        }
        finally
        {
            ComRelease.Release(comments);
        }
    }

    // -----------------------------------------------------------------------
    // Stage 4.2: formatting, headers/footers, page setup
    // -----------------------------------------------------------------------

    public Task<FormatResult> SetFormatAsync(string document, int paragraphIndex, int? charStart, int? charEnd,
        WordFormatSpec spec, CancellationToken cancellationToken = default)
    {
        WordValidation.ValidateFormatSpec(spec, charStart, charEnd);
        return com.InvokeAsync(() =>
        {
            var doc = AcquireDocument(document);
            var paras = GetTopLevelParagraphs(doc);
            try
            {
                if (paragraphIndex < 1 || paragraphIndex > paras.Count)
                {
                    throw OfficeMcpException.InvalidData($"paragraphIndex {paragraphIndex} вне диапазона: в документе {paras.Count} абзацев.");
                }

                var para = paras[paragraphIndex - 1];
                var prng = para.Range;
                int start, end;
                try
                {
                    var textLength = prng.End - prng.Start - 1; // exclude the paragraph mark
                    start = charStart ?? 0;
                    end = charEnd ?? textLength;
                    if (WordValidation.HasCharAttributes(spec))
                    {
                        WordValidation.ValidateCharRange(start, end, textLength);
                        var rng = doc.Range(prng.Start + start, prng.Start + end);
                        try
                        {
                            var font = rng.Font;
                            try
                            {
                                ApplyFont(font, spec.Bold, spec.Italic, spec.Underline, spec.Size, spec.Color, spec.Font);
                            }
                            finally
                            {
                                ComRelease.Release(font);
                            }
                        }
                        finally
                        {
                            ComRelease.Release(rng);
                        }
                    }

                    // Style first: Range.Style assignment clears ALL direct formatting (paragraph,
                    // character, numbering). Capture direct overrides from the Flat OPC XML (rPr/pPr
                    // contain only direct formatting) and restore them after applying the style.
                    if (spec.Style is not null)
                    {
                        var direct = ReadDirectFormatting(prng);
                        var capturedList = prng.ListFormat;
                        WdListType listType;
                        try
                        {
                            listType = capturedList.ListType;
                        }
                        finally
                        {
                            ComRelease.Release(capturedList);
                        }

                        object styleValue = WordStyles.Resolve(spec.Style).Builtin;
                        prng.set_Style(ref styleValue);

                        RestoreDirectFormatting(doc, prng, para, direct);
                        if (listType is WdListType.wdListBullet or WdListType.wdListSimpleNumbering)
                        {
                            var restoredList = prng.ListFormat;
                            try
                            {
                                if (listType == WdListType.wdListBullet) { restoredList.ApplyBulletDefault(); }
                                else { restoredList.ApplyNumberDefault(); }
                            }
                            finally
                            {
                                ComRelease.Release(restoredList);
                            }
                        }
                    }
                    if (spec.Alignment is not null)
                    {
                        para.Alignment = MapAlignment(WordValidation.NormalizeAlignment(spec.Alignment));
                    }
                    if (spec.SpaceBefore is not null || spec.SpaceAfter is not null || spec.LineSpacing is not null)
                    {
                        var format = para.Format;
                        try
                        {
                            if (spec.SpaceBefore is { } before) { format.SpaceBefore = (float)before; }
                            if (spec.SpaceAfter is { } after) { format.SpaceAfter = (float)after; }
                            if (spec.LineSpacing is { } multiple)
                            {
                                format.LineSpacingRule = WdLineSpacing.wdLineSpaceMultiple;
                                format.LineSpacing = (float)(12 * multiple);
                            }
                        }
                        finally
                        {
                            ComRelease.Release(format);
                        }
                    }
                    if (spec.List is not null)
                    {
                        var listFormat = prng.ListFormat;
                        try
                        {
                            switch (WordValidation.NormalizeList(spec.List))
                            {
                                case "bullet": listFormat.ApplyBulletDefault(); break;
                                case "number": listFormat.ApplyNumberDefault(); break;
                                default: listFormat.RemoveNumbers(); break;
                            }
                        }
                        finally
                        {
                            ComRelease.Release(listFormat);
                        }
                    }
                }
                finally
                {
                    ComRelease.Release(prng);
                }

                return new FormatResult(paragraphIndex, start, end, OpenXmlDocumentService.AppliedNames(spec));
            }
            finally
            {
                ReleaseAll(paras);
                ComRelease.Release(doc);
            }
        }, cancellationToken);
    }

    public Task<HeaderFooterResult> SetHeaderFooterAsync(string document, string part, string text = "",
        bool pageNumber = false, string? alignment = null, CancellationToken cancellationToken = default)
    {
        var kind = WordValidation.NormalizeHeaderFooterPart(part);
        var align = WordValidation.NormalizeAlignment(alignment);
        text ??= "";
        return com.InvokeAsync(() =>
        {
            var doc = AcquireDocument(document);
            try
            {
                // Single-section scope: headers/footers and page setup apply to section 1.
                var sections = doc.Sections;
                var section = sections[1];
                var hf = kind == "header"
                    ? section.Headers[WdHeaderFooterIndex.wdHeaderFooterPrimary]
                    : section.Footers[WdHeaderFooterIndex.wdHeaderFooterPrimary];
                try
                {
                    var rng = hf.Range;
                    try
                    {
                        rng.Text = text + (pageNumber && text.Length > 0 ? "\t" : "");
                    }
                    finally
                    {
                        ComRelease.Release(rng);
                    }

                    if (pageNumber)
                    {
                        var fieldRange = hf.Range;
                        try
                        {
                            // Insert before the story's final paragraph mark.
                            fieldRange.Start = fieldRange.End - 1;
                            fieldRange.End = fieldRange.Start;
                            var fields = fieldRange.Fields;
                            try
                            {
                                object fieldType = WdFieldType.wdFieldPage;
                                fields.Add(fieldRange, ref fieldType);
                            }
                            finally
                            {
                                ComRelease.Release(fields);
                            }
                        }
                        finally
                        {
                            ComRelease.Release(fieldRange);
                        }
                    }

                    var hrng = hf.Range;
                    var hparas = hrng.Paragraphs;
                    var hpara = hparas[1];
                    try
                    {
                        hpara.Alignment = MapAlignment(align);
                    }
                    finally
                    {
                        ComRelease.Release(hpara, hparas, hrng);
                    }
                }
                finally
                {
                    ComRelease.Release(hf, section, sections);
                }

                return new HeaderFooterResult(kind, text, pageNumber, align);
            }
            finally
            {
                ComRelease.Release(doc);
            }
        }, cancellationToken);
    }

    public Task<PageSetupResult> SetPageSetupAsync(string document, WordPageSetupSpec spec,
        CancellationToken cancellationToken = default)
    {
        WordValidation.ValidatePageSetup(spec);
        return com.InvokeAsync(() =>
        {
            var doc = AcquireDocument(document);
            try
            {
                var setup = doc.PageSetup;
                try
                {
                    if (spec.PaperSize is not null)
                    {
                        setup.PaperSize = MapPaperSize(WordPageSizes.Resolve(spec.PaperSize)!.Name);
                    }
                    if (WordPageSizes.NormalizeOrientation(spec.Orientation) is { } orient)
                    {
                        setup.Orientation = orient == "landscape"
                            ? WdOrientation.wdOrientLandscape
                            : WdOrientation.wdOrientPortrait;
                    }
                    if (spec.MarginTop is { } mt) { setup.TopMargin = (float)mt; }
                    if (spec.MarginBottom is { } mb) { setup.BottomMargin = (float)mb; }
                    if (spec.MarginLeft is { } ml) { setup.LeftMargin = (float)ml; }
                    if (spec.MarginRight is { } mr) { setup.RightMargin = (float)mr; }

                    return new PageSetupResult(
                        setup.Orientation == WdOrientation.wdOrientLandscape ? "landscape" : "portrait",
                        PaperSizeName(setup.PaperSize),
                        setup.TopMargin, setup.BottomMargin, setup.LeftMargin, setup.RightMargin);
                }
                finally
                {
                    ComRelease.Release(setup);
                }
            }
            finally
            {
                ComRelease.Release(doc);
            }
        }, cancellationToken);
    }

    // -----------------------------------------------------------------------
    // Stage 4.3: tables and images
    // -----------------------------------------------------------------------

    public Task<CreateTableResult> CreateTableAsync(string document, string[][] data, int? paragraphIndex = null,
        bool hasHeader = false, string? style = null, CancellationToken cancellationToken = default)
    {
        WordValidation.ValidateTableData(data);
        var tableStyle = WordValidation.NormalizeTableStyle(style);
        return com.InvokeAsync(() =>
        {
            var doc = AcquireDocument(document);
            try
            {
                var rng = GetInsertionRange(doc, paragraphIndex);
                try
                {
                    var table = doc.Tables.Add(rng, data.Length, data[0].Length,
                        WdDefaultTableBehavior.wdWord9TableBehavior, WdAutoFitBehavior.wdAutoFitWindow);
                    try
                    {
                        FillTable(table, data);
                        ApplyTableBorders(table, tableStyle == "grid");
                        if (hasHeader)
                        {
                            var firstRow = table.Rows[1];
                            try
                            {
                                var rowRange = firstRow.Range;
                                var font = rowRange.Font;
                                try
                                {
                                    font.Bold = 1;
                                }
                                finally
                                {
                                    ComRelease.Release(font, rowRange);
                                }
                                // HeadingFormat принимает только -1/0, значение 1 вызывает ArgumentException.
                                firstRow.HeadingFormat = -1;
                            }
                            finally
                            {
                                ComRelease.Release(firstRow);
                            }
                        }
                        return new CreateTableResult(TableIndexOf(doc, table), data.Length, data[0].Length);
                    }
                    finally
                    {
                        ComRelease.Release(table);
                    }
                }
                finally
                {
                    ComRelease.Release(rng);
                }
            }
            finally
            {
                ComRelease.Release(doc);
            }
        }, cancellationToken);
    }

    public Task<ReadTableResult> ReadTableAsync(string document, int tableIndex, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var doc = AcquireDocument(document);
            try
            {
                var table = GetTable(doc, tableIndex);
                try
                {
                    var rows = table.Rows;
                    try
                    {
                        var cells = new string[rows.Count][];
                        for (var r = 1; r <= rows.Count; r++)
                        {
                            var row = rows[r];
                            var rowCells = row.Cells;
                            try
                            {
                                var line = new string[rowCells.Count];
                                for (var c = 1; c <= rowCells.Count; c++)
                                {
                                    var cell = rowCells[c];
                                    var rng = cell.Range;
                                    try
                                    {
                                        line[c - 1] = CellText(rng.Text);
                                    }
                                    finally
                                    {
                                        ComRelease.Release(rng, cell);
                                    }
                                }
                                cells[r - 1] = line;
                            }
                            finally
                            {
                                ComRelease.Release(rowCells, row);
                            }
                        }
                        return new ReadTableResult(tableIndex, cells.Length,
                            cells.Length == 0 ? 0 : cells.Max(x => x.Length), cells);
                    }
                    finally
                    {
                        ComRelease.Release(rows);
                    }
                }
                finally
                {
                    ComRelease.Release(table);
                }
            }
            finally
            {
                ComRelease.Release(doc);
            }
        }, cancellationToken);

    public Task<WriteTableResult> WriteTableAsync(string document, int tableIndex, int? row = null, int? col = null,
        string? text = null, string[][]? appendRows = null, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var doc = AcquireDocument(document);
            try
            {
                var table = GetTable(doc, tableIndex);
                try
                {
                    var (rowCount, colCount) = TableDimensions(table);
                    WordValidation.ValidateWriteTable(row, col, text, appendRows, rowCount, colCount);

                    var appended = 0;
                    if (appendRows is not null)
                    {
                        foreach (var cells in appendRows)
                        {
                            var newRow = table.Rows.Add();
                            try
                            {
                                var rowCells = newRow.Cells;
                                try
                                {
                                    for (var c = 0; c < cells.Length; c++)
                                    {
                                        var cell = rowCells[c + 1];
                                        try
                                        {
                                            SetCellText(cell, cells[c] ?? "");
                                        }
                                        finally
                                        {
                                            ComRelease.Release(cell);
                                        }
                                    }
                                }
                                finally
                                {
                                    ComRelease.Release(rowCells);
                                }
                            }
                            finally
                            {
                                ComRelease.Release(newRow);
                            }
                        }
                        appended = appendRows.Length;
                    }
                    else
                    {
                        var targetRow = table.Rows[row!.Value];
                        try
                        {
                            var rowCells = targetRow.Cells;
                            try
                            {
                                if (col > rowCells.Count)
                                {
                                    throw OfficeMcpException.InvalidData($"col {col} вне диапазона: в строке {row} {rowCells.Count} ячеек.");
                                }
                                var cell = rowCells[col!.Value];
                                try
                                {
                                    SetCellText(cell, text!);
                                }
                                finally
                                {
                                    ComRelease.Release(cell);
                                }
                            }
                            finally
                            {
                                ComRelease.Release(rowCells);
                            }
                        }
                        finally
                        {
                            ComRelease.Release(targetRow);
                        }
                    }

                    var (finalRows, finalCols) = TableDimensions(table);
                    return new WriteTableResult(tableIndex, finalRows, finalCols,
                        appendRows is not null ? "appendRows" : "cell", row, col, appended);
                }
                finally
                {
                    ComRelease.Release(table);
                }
            }
            finally
            {
                ComRelease.Release(doc);
            }
        }, cancellationToken);

    public Task<InsertImageResult> InsertImageAsync(string document, string imagePath, int? paragraphIndex = null,
        double? width = null, double? height = null, CancellationToken cancellationToken = default)
    {
        WordValidation.ValidateImageDimensions(width, height);
        var imageFull = paths.ValidateFilePath(imagePath);
        if (!File.Exists(imageFull))
        {
            throw new OfficeMcpException(OfficeErrorCode.FileNotFound, $"Файл изображения '{imageFull}' не найден.");
        }
        var image = WordImages.Detect(File.ReadAllBytes(imageFull));
        var (w, h) = WordImages.TargetPoints(image, width, height);

        return com.InvokeAsync(() =>
        {
            var doc = AcquireDocument(document);
            try
            {
                int total;
                int markerPos;
                if (paragraphIndex is null)
                {
                    var content = doc.Content;
                    try
                    {
                        markerPos = content.End - 1;
                    }
                    finally
                    {
                        ComRelease.Release(content);
                    }
                    total = CountTopLevel(doc);
                }
                else
                {
                    var paras = GetTopLevelParagraphs(doc);
                    try
                    {
                        WordValidation.ValidateAnchorParagraph(paragraphIndex, paras.Count);
                        total = paras.Count;
                        var anchorRange = paras[paragraphIndex.Value - 1].Range;
                        try
                        {
                            markerPos = anchorRange.End - 1;
                        }
                        finally
                        {
                            ComRelease.Release(anchorRange);
                        }
                    }
                    finally
                    {
                        ReleaseAll(paras);
                    }
                }

                // Insert a paragraph mark before the anchor's own mark: the anchor keeps its
                // text and a new empty paragraph appears right after it (works at doc end too).
                var markRange = doc.Range(markerPos, markerPos);
                try
                {
                    markRange.InsertBefore("\r");
                }
                finally
                {
                    ComRelease.Release(markRange);
                }

                var shapeRange = doc.Range(markerPos + 1, markerPos + 1);
                try
                {
                    var shape = doc.InlineShapes.AddPicture(imageFull, LinkToFile: false, SaveWithDocument: true, Range: shapeRange);
                    try
                    {
                        // Both modes set explicit dimensions so sizes match regardless of image DPI.
                        shape.LockAspectRatio = Microsoft.Office.Core.MsoTriState.msoFalse;
                        shape.Width = (float)w;
                        shape.Height = (float)h;
                        return new InsertImageResult(paragraphIndex is null ? total + 1 : paragraphIndex.Value + 1,
                            shape.Width, shape.Height);
                    }
                    finally
                    {
                        ComRelease.Release(shape);
                    }
                }
                finally
                {
                    ComRelease.Release(shapeRange);
                }
            }
            finally
            {
                ComRelease.Release(doc);
            }
        }, cancellationToken);
    }

    private WordRange GetInsertionRange(WordDocument doc, int? paragraphIndex)
    {
        if (paragraphIndex is null)
        {
            var content = doc.Content;
            try
            {
                return doc.Range(content.End - 1, content.End - 1);
            }
            finally
            {
                ComRelease.Release(content);
            }
        }

        var paras = GetTopLevelParagraphs(doc);
        try
        {
            WordValidation.ValidateAnchorParagraph(paragraphIndex, paras.Count);
            var rng = paras[paragraphIndex.Value - 1].Range;
            rng.Collapse(WdCollapseDirection.wdCollapseEnd);
            return rng;
        }
        finally
        {
            ReleaseAll(paras);
        }
    }

    private static Table GetTable(WordDocument doc, int tableIndex)
    {
        var tables = doc.Tables;
        try
        {
            WordValidation.ValidateTableIndex(tableIndex, tables.Count);
            return tables[tableIndex];
        }
        finally
        {
            ComRelease.Release(tables);
        }
    }

    private static (int Rows, int Columns) TableDimensions(Table table)
    {
        var rows = table.Rows;
        try
        {
            var firstRow = rows[1];
            var cells = firstRow.Cells;
            try
            {
                return (rows.Count, cells.Count);
            }
            finally
            {
                ComRelease.Release(cells, firstRow);
            }
        }
        finally
        {
            ComRelease.Release(rows);
        }
    }

    private static void FillTable(Table table, string[][] data)
    {
        for (var r = 0; r < data.Length; r++)
        {
            for (var c = 0; c < data[r].Length; c++)
            {
                var cell = table.Cell(r + 1, c + 1);
                try
                {
                    SetCellText(cell, data[r][c] ?? "");
                }
                finally
                {
                    ComRelease.Release(cell);
                }
            }
        }
    }

    private static void SetCellText(Cell cell, string text)
    {
        var rng = cell.Range;
        try
        {
            // Exclude the end-of-cell marker so the cell keeps its structure.
            rng.MoveEnd(WdUnits.wdCharacter, -1);
            rng.Text = text.Replace("\n", "\v");
        }
        finally
        {
            ComRelease.Release(rng);
        }
    }

    private static string CellText(string raw) =>
        raw.TrimEnd('\r', '\a').Replace('\r', '\n').Replace('\v', '\n');

    private static void ApplyTableBorders(Table table, bool grid)
    {
        var borders = table.Borders;
        try
        {
            var line = grid ? WdLineStyle.wdLineStyleSingle : WdLineStyle.wdLineStyleNone;
            borders.OutsideLineStyle = line;
            borders.InsideLineStyle = line;
            if (grid)
            {
                borders.OutsideLineWidth = WdLineWidth.wdLineWidth050pt;
                borders.InsideLineWidth = WdLineWidth.wdLineWidth050pt;
            }
        }
        finally
        {
            ComRelease.Release(borders);
        }
    }

    private static int TableIndexOf(WordDocument doc, Table table)
    {
        var targetRange = table.Range;
        int target;
        try
        {
            target = targetRange.Start;
        }
        finally
        {
            ComRelease.Release(targetRange);
        }

        var tables = doc.Tables;
        try
        {
            for (var i = 1; i <= tables.Count; i++)
            {
                var t = tables[i];
                var rng = t.Range;
                try
                {
                    if (rng.Start == target)
                    {
                        return i;
                    }
                }
                finally
                {
                    ComRelease.Release(rng, t);
                }
            }
            return tables.Count;
        }
        finally
        {
            ComRelease.Release(tables);
        }
    }

    private static void ApplyFont(Font font, bool? bold, bool? italic, bool? underline, double? size, string? color, string? fontName)
    {
        if (bold is { } b) { font.Bold = b ? 1 : 0; }
        if (italic is { } i) { font.Italic = i ? 1 : 0; }
        if (underline is { } u) { font.Underline = u ? WdUnderline.wdUnderlineSingle : WdUnderline.wdUnderlineNone; }
        if (size is { } s) { font.Size = (float)s; }
        if (color is { } c)
        {
            var rgb = Convert.ToInt32(c, 16);
            font.Color = (WdColor)(((rgb >> 16) & 0xFF) | (((rgb >> 8) & 0xFF) << 8) | ((rgb & 0xFF) << 16));
        }
        if (fontName is { } name) { font.Name = name; }
    }

    private sealed record DirectCharSegment(int Offset, int Length, bool? Bold, bool? Italic, bool? Underline, double? Size, string? Color, string? Font);

    private sealed record DirectFormatting(string? Alignment, double? SpaceBefore, double? SpaceAfter,
        double? LinePoints, WdLineSpacing? LineRule, List<DirectCharSegment> Chars);

    /// <summary>
    /// Reads direct (non-style) formatting of a paragraph from its Flat OPC XML. Runs inside
    /// hyperlinks/fields count toward offsets but are not captured (same limitation as file mode).
    /// </summary>
    private static DirectFormatting ReadDirectFormatting(WordRange prng)
    {
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        var xml = XDocument.Parse(prng.WordOpenXML);
        var p = xml.Descendants(w + "body").FirstOrDefault()?.Element(w + "p");
        if (p is null)
        {
            return new DirectFormatting(null, null, null, null, null, []);
        }

        string? alignment = null;
        double? before = null, after = null, linePoints = null;
        WdLineSpacing? lineRule = null;
        if (p.Element(w + "pPr") is { } pPr)
        {
            alignment = pPr.Element(w + "jc")?.Attribute(w + "val")?.Value switch
            {
                "left" => "left",
                "center" => "center",
                "right" => "right",
                "both" => "justify",
                _ => null,
            };
            if (pPr.Element(w + "spacing") is { } spacing)
            {
                if (double.TryParse(spacing.Attribute(w + "before")?.Value, out var b)) { before = b / 20; }
                if (double.TryParse(spacing.Attribute(w + "after")?.Value, out var a)) { after = a / 20; }
                if (double.TryParse(spacing.Attribute(w + "line")?.Value, out var line))
                {
                    linePoints = line / 20;
                    lineRule = spacing.Attribute(w + "lineRule")?.Value switch
                    {
                        "exact" => WdLineSpacing.wdLineSpaceExactly,
                        "atLeast" => WdLineSpacing.wdLineSpaceAtLeast,
                        _ => WdLineSpacing.wdLineSpaceMultiple,
                    };
                }
            }
        }

        var chars = new List<DirectCharSegment>();
        var offset = 0;
        void Walk(XElement el)
        {
            foreach (var child in el.Elements())
            {
                var name = child.Name.LocalName;
                if (name == "t")
                {
                    offset += child.Value.Length;
                }
                else if (name is "tab" or "br" or "cr" or "softHyphen" or "noBreakHyphen" or "sym")
                {
                    offset += 1;
                }
                else if (name is "pPr" or "rPr" or "instrText" or "delText" or "fldChar")
                {
                    // No visible text contribution.
                }
                else if (name == "r")
                {
                    var runStart = offset;
                    Walk(child);
                    if (ReferenceEquals(el, p) && offset > runStart && child.Element(w + "rPr") is { } rPr
                        && ParseCharSegment(runStart, offset - runStart, rPr, w) is { } segment)
                    {
                        chars.Add(segment);
                    }
                }
                else
                {
                    Walk(child);
                }
            }
        }
        Walk(p);
        return new DirectFormatting(alignment, before, after, linePoints, lineRule, chars);
    }

    private static DirectCharSegment? ParseCharSegment(int offset, int length, XElement rPr, XNamespace w)
    {
        var bold = ReadOnOff(rPr.Element(w + "b"), w);
        var italic = ReadOnOff(rPr.Element(w + "i"), w);
        bool? underline = rPr.Element(w + "u") is { } u
            ? (u.Attribute(w + "val")?.Value ?? "single") != "none"
            : null;
        double? size = double.TryParse(rPr.Element(w + "sz")?.Attribute(w + "val")?.Value, out var sz) ? sz / 2 : null;
        string? color = rPr.Element(w + "color")?.Attribute(w + "val")?.Value is { } c && c != "auto" ? c : null;
        string? font = rPr.Element(w + "rFonts")?.Attribute(w + "ascii")?.Value;
        return bold is null && italic is null && underline is null && size is null && color is null && font is null
            ? null
            : new DirectCharSegment(offset, length, bold, italic, underline, size, color, font);
    }

    private static bool? ReadOnOff(XElement? element, XNamespace w) => element is null
        ? null
        : element.Attribute(w + "val")?.Value is { } val
            ? val is "1" or "on" or "true"
            : true;

    private static void RestoreDirectFormatting(WordDocument doc, WordRange prng, WordParagraph para, DirectFormatting direct)
    {
        if (direct.Alignment is { } align)
        {
            para.Alignment = MapAlignment(align);
        }
        if (direct.SpaceBefore is not null || direct.SpaceAfter is not null || direct.LineRule is not null)
        {
            var format = para.Format;
            try
            {
                if (direct.SpaceBefore is { } before) { format.SpaceBefore = (float)before; }
                if (direct.SpaceAfter is { } after) { format.SpaceAfter = (float)after; }
                if (direct.LineRule is { } rule)
                {
                    format.LineSpacingRule = rule;
                    format.LineSpacing = (float)direct.LinePoints!;
                }
            }
            finally
            {
                ComRelease.Release(format);
            }
        }
        foreach (var segment in direct.Chars)
        {
            var rng = doc.Range(prng.Start + segment.Offset, prng.Start + segment.Offset + segment.Length);
            var font = rng.Font;
            try
            {
                ApplyFont(font, segment.Bold, segment.Italic, segment.Underline, segment.Size, segment.Color, segment.Font);
            }
            finally
            {
                ComRelease.Release(font, rng);
            }
        }
    }

    private static WdParagraphAlignment MapAlignment(string alignment) => alignment switch
    {
        "center" => WdParagraphAlignment.wdAlignParagraphCenter,
        "right" => WdParagraphAlignment.wdAlignParagraphRight,
        "justify" => WdParagraphAlignment.wdAlignParagraphJustify,
        _ => WdParagraphAlignment.wdAlignParagraphLeft,
    };

    private static WdPaperSize MapPaperSize(string name) => name switch
    {
        "a3" => WdPaperSize.wdPaperA3,
        "a5" => WdPaperSize.wdPaperA5,
        "letter" => WdPaperSize.wdPaperLetter,
        "legal" => WdPaperSize.wdPaperLegal,
        _ => WdPaperSize.wdPaperA4,
    };

    private static string PaperSizeName(WdPaperSize size) => size switch
    {
        WdPaperSize.wdPaperA4 => "a4",
        WdPaperSize.wdPaperA3 => "a3",
        WdPaperSize.wdPaperA5 => "a5",
        WdPaperSize.wdPaperLetter => "letter",
        WdPaperSize.wdPaperLegal => "legal",
        _ => "custom",
    };

    private static List<WordParagraph> GetTopLevelParagraphs(WordDocument doc)
    {
        var result = new List<WordParagraph>();
        var paragraphs = doc.Paragraphs;
        try
        {
            for (var i = 1; i <= paragraphs.Count; i++)
            {
                var p = paragraphs[i];
                var rng = p.Range;
                bool inTable;
                try
                {
                    inTable = (bool)rng.Information[WdInformation.wdWithInTable];
                }
                finally
                {
                    ComRelease.Release(rng);
                }

                if (inTable)
                {
                    ComRelease.Release(p);
                }
                else
                {
                    result.Add(p);
                }
            }
        }
        catch
        {
            ReleaseAll(result);
            throw;
        }
        finally
        {
            ComRelease.Release(paragraphs);
        }

        return result;
    }

    private int CountTopLevel(WordDocument doc)
    {
        var paras = GetTopLevelParagraphs(doc);
        var count = paras.Count;
        ReleaseAll(paras);
        return count;
    }

    private string ReadStyle(WordDocument doc, WordRange rng)
    {
        var styleObj = rng.get_Style();
        if (styleObj is WordStyle style)
        {
            try
            {
                var nameLocal = style.NameLocal;
                return GetStyleNameMap(doc).TryGetValue(nameLocal, out var canonical) ? canonical : nameLocal;
            }
            finally
            {
                ComRelease.Release(style);
            }
        }

        return "Normal";
    }

    private Dictionary<string, string> GetStyleNameMap(WordDocument doc)
    {
        if (_styleNameMap is not null)
        {
            return _styleNameMap;
        }

        var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var styles = doc.Styles;
        try
        {
            foreach (var entry in WordStyles.Catalog)
            {
                var style = styles[entry.Builtin];
                try
                {
                    map[style.NameLocal] = entry.Canonical;
                }
                finally
                {
                    ComRelease.Release(style);
                }
            }
        }
        finally
        {
            ComRelease.Release(styles);
        }

        _styleNameMap = map;
        return map;
    }

    private static int CountCollection(dynamic collection)
    {
        try
        {
            return (int)collection.Count;
        }
        finally
        {
            ComRelease.Release(collection);
        }
    }

    private static string NormalizeText(string text) =>
        text.TrimEnd('\r').Replace('\v', '\n');

    private static void ReleaseAll(List<WordParagraph> paras)
    {
        foreach (var p in paras)
        {
            ComRelease.Release(p);
        }
    }
}
