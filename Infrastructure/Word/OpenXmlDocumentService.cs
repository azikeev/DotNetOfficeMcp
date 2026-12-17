using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeDotNetMCP.Infrastructure.Io;
using OfficeDotNetMCP.Infrastructure.Office;
using DW = DocumentFormat.OpenXml.Drawing;

namespace OfficeDotNetMCP.Infrastructure.Word;

/// <summary>
/// File-mode Word operations on .docx via Open XML - no installed Word required.
/// Paragraphs are addressed by 1-based index among top-level body paragraphs (table cell
/// paragraphs are not counted, matching word_live_*). Styles use canonical locale-independent
/// names. Text replacement edits text nodes in place: per-run formatting, hyperlinks,
/// bookmarks, fields, comments and drawings are preserved.
/// </summary>
public sealed partial class OpenXmlDocumentService(PathGuard paths)
{
    public string CreateDocument(string path, IReadOnlyList<ParagraphSeed>? paragraphs = null)
    {
        var full = paths.ValidateFilePath(path);
        if (File.Exists(full))
        {
            throw OfficeMcpException.WordFileAlreadyExists(full);
        }

        Directory.CreateDirectory(Path.GetDirectoryName(full)!);

        AtomicFile.Create(full, temp =>
        {
            using var doc = WordprocessingDocument.Create(temp, WordprocessingDocumentType.Document);
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body());
            EnsureNormalStyle(main);

            var body = main.Document!.Body!;
            var seeds = paragraphs is null or { Count: 0 } ? [new ParagraphSeed("")] : paragraphs;
            foreach (var seed in seeds)
            {
                var entry = WordStyles.Resolve(seed.Style);
                var styleId = EnsureStyle(main, entry);
                body.Append(BuildParagraph(seed.Text ?? "", styleId, pageBreakBefore: false));
            }

            body.Append(new SectionProperties());
            main.Document.Save();
        }, word: true);
        return full;
    }

    public ReadTextResult ReadText(string path, int startIndex = 1, int maxParagraphs = 200)
    {
        var full = ValidateExisting(path);
        using var doc = OpenRead(full);
        var main = GetMainPart(doc);
        var paras = main.Document!.Body!.Elements<Paragraph>().ToList();
        WordValidation.ValidatePage(startIndex, maxParagraphs, paras.Count);

        var styles = main.StyleDefinitionsPart;
        var slice = paras.Skip(startIndex - 1).Take(maxParagraphs)
            .Select((p, k) => new ParagraphInfo(startIndex + k, ResolveStyle(p, styles), ExtractText(p)))
            .ToArray();
        int? next = startIndex + slice.Length <= paras.Count ? startIndex + slice.Length : null;
        return new ReadTextResult(paras.Count, startIndex, slice, next);
    }

    public DocumentStructure GetStructure(string path)
    {
        var full = ValidateExisting(path);
        using var doc = OpenRead(full);
        var main = GetMainPart(doc);
        var body = main.Document!.Body!;
        var styles = main.StyleDefinitionsPart;

        var headings = new List<HeadingInfo>();
        var index = 0;
        foreach (var p in body.Elements<Paragraph>())
        {
            index++;
            var style = ResolveStyle(p, styles);
            var level = WordStyles.HeadingLevel(style);
            if (level > 0)
            {
                headings.Add(new HeadingInfo(index, level, ExtractText(p)));
            }
        }

        // The final section always exists: explicit body sectPr or implicit default properties.
        var sectionCount = body.Descendants<ParagraphProperties>().Count(pp => pp.SectionProperties is not null) + 1;

        return new DocumentStructure(
            index,
            [.. headings],
            body.Elements<Table>().Count(),
            body.Descendants<Drawing>().Count(),
            sectionCount);
    }

    public InsertResult InsertParagraphs(string path, string[] texts, string? style = null,
        string? position = null, int? index = null, bool pageBreakBefore = false)
    {
        var pos = WordValidation.NormalizePosition(position);
        var entry = WordStyles.Resolve(style);
        var full = ValidateExisting(path);
        EnsureNotWordLocked(full);

        return AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var main = GetMainPart(doc);
            var body = main.Document!.Body!;
            var paras = body.Elements<Paragraph>().ToList();
            WordValidation.ValidateInsert(texts, pos, index, paras.Count);

            var styleId = EnsureStyle(main, entry);
            var firstIndex = pos == "before" ? index!.Value : pos == "after" ? index!.Value + 1 : paras.Count + 1;
            var newParas = texts.Select((t, k) => BuildParagraph(t ?? "", styleId, pageBreakBefore && k == 0)).ToList();

            if (pos == "before")
            {
                var anchor = paras[index!.Value - 1];
                foreach (var p in newParas)
                {
                    body.InsertBefore(p, anchor);
                }
            }
            else if (pos == "after")
            {
                OpenXmlElement current = paras[index!.Value - 1];
                foreach (var p in newParas)
                {
                    current = current.InsertAfterSelf(p);
                }
            }
            else
            {
                var sectPr = body.Elements<SectionProperties>().FirstOrDefault();
                foreach (var p in newParas)
                {
                    if (sectPr is not null)
                    {
                        body.InsertBefore(p, sectPr);
                    }
                    else
                    {
                        body.Append(p);
                    }
                }
            }

            main.Document.Save();
            return new InsertResult(texts.Length, firstIndex, body.Elements<Paragraph>().Count());
        }, word: true);
    }

    public DeleteResult DeleteParagraphs(string path, int startIndex, int? endIndex = null)
    {
        var end = endIndex ?? startIndex;
        var full = ValidateExisting(path);
        EnsureNotWordLocked(full);

        return AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var main = GetMainPart(doc);
            var body = main.Document!.Body!;
            var paras = body.Elements<Paragraph>().ToList();
            WordValidation.ValidateDelete(startIndex, end, paras.Count);
            CheckParagraphDeletion(paras, startIndex - 1, end - 1);

            var commentIds = new HashSet<string>();
            var imageRelIds = new HashSet<string>();
            for (var i = startIndex - 1; i < end; i++)
            {
                foreach (var el in paras[i].Descendants<OpenXmlElement>())
                {
                    if (CommentAnchorId(el) is { } id)
                    {
                        commentIds.Add(id);
                    }
                    if (el is DW.Blip blip)
                    {
                        if (blip.Embed?.Value is { } embed) { imageRelIds.Add(embed); }
                        if (blip.Link?.Value is { } link) { imageRelIds.Add(link); }
                    }
                }
                paras[i].Remove();
            }

            // Drop comment records that lost every anchor so deleted text does not leak
            // through word/comments.xml; partially anchored comments are preserved.
            foreach (var id in commentIds)
            {
                if (!body.Descendants<OpenXmlElement>().Any(el => CommentAnchorId(el) == id))
                {
                    RemoveCommentById(main, id);
                }
            }

            // Drop image parts whose every reference disappeared with the deleted paragraphs;
            // images still referenced elsewhere in the body are preserved.
            if (imageRelIds.Count > 0)
            {
                var stillUsed = body.Descendants<DW.Blip>()
                    .SelectMany(b => new[] { b.Embed?.Value, b.Link?.Value })
                    .Where(id => id is not null)
                    .Select(id => id!)
                    .ToHashSet();
                var partPairs = main.Parts.ToList();
                foreach (var relId in imageRelIds.Where(id => !stillUsed.Contains(id)))
                {
                    if (partPairs.FirstOrDefault(p => p.RelationshipId == relId).OpenXmlPart is ImagePart imagePart
                        && !partPairs.Any(p => ReferenceEquals(p.OpenXmlPart, imagePart) && stillUsed.Contains(p.RelationshipId)))
                    {
                        main.DeletePart(imagePart);
                    }
                }
            }

            // A Word body must keep at least one paragraph (Word itself keeps an empty one).
            if (!body.Elements<Paragraph>().Any())
            {
                var empty = new Paragraph();
                var sectPr = body.Elements<SectionProperties>().FirstOrDefault();
                if (sectPr is not null)
                {
                    body.InsertBefore(empty, sectPr);
                }
                else
                {
                    body.Append(empty);
                }
            }

            main.Document.Save();
            return new DeleteResult(end - startIndex + 1, body.Elements<Paragraph>().Count());
        }, word: true);
    }

    public ReplaceResult ReplaceText(string path, string find, string replace,
        bool matchCase = false, bool wholeWord = false, int maxReplacements = 1000)
    {
        WordValidation.ValidateReplace(find, replace, maxReplacements);
        var full = ValidateExisting(path);
        EnsureNotWordLocked(full);

        var regex = BuildFindRegex(find, matchCase, wholeWord);

        return AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var main = GetMainPart(doc);
            var body = main.Document!.Body!;

            var matches = new List<ReplaceMatch>();
            var index = 0;
            foreach (var p in body.Elements<Paragraph>().ToList())
            {
                index++;
                if (matches.Count >= maxReplacements)
                {
                    break;
                }

                var text = ExtractText(p);
                var found = regex.Matches(text);
                var allowed = Math.Min(found.Count, maxReplacements - matches.Count);
                if (allowed == 0)
                {
                    continue;
                }

                var spans = new List<(int Start, int Length)>(allowed);
                for (var k = 0; k < allowed; k++)
                {
                    matches.Add(new ReplaceMatch(index, found[k].Index));
                    spans.Add((found[k].Index, found[k].Length));
                }

                ReplaceInParagraph(p, spans, replace);
            }

            main.Document.Save();
            return new ReplaceResult(matches.Count, [.. matches]);
        }, word: true);
    }

    internal static Regex BuildFindRegex(string find, bool matchCase, bool wholeWord)
    {
        var pattern = Regex.Escape(find);
        if (wholeWord)
        {
            pattern = $@"(?<!\w){pattern}(?!\w)";
        }
        return new Regex(pattern, matchCase ? RegexOptions.None : RegexOptions.IgnoreCase);
    }

    private static string? CommentAnchorId(OpenXmlElement el) => el switch
    {
        CommentRangeStart crs => crs.Id?.Value,
        CommentRangeEnd cre => cre.Id?.Value,
        CommentReference cr => cr.Id?.Value,
        _ => null,
    };

    private string ValidateExisting(string path)
    {
        var full = paths.ValidateFilePath(path);
        if (!File.Exists(full))
        {
            throw OfficeMcpException.WordFileNotFound(full);
        }
        return full;
    }

    private static void EnsureNotWordLocked(string path) => FileLock.EnsureNotLocked(path, word: true);

    private static MainDocumentPart GetMainPart(WordprocessingDocument doc) =>
        doc.MainDocumentPart ?? throw OfficeMcpException.InvalidData("файл не является документом Word (.docx).");

    private static WordprocessingDocument OpenRead(string path)
    {
        try
        {
            return WordprocessingDocument.Open(path, isEditable: false);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            throw FileErrors.Classify(path, ex, word: true);
        }
    }

    private static WordprocessingDocument OpenWrite(string path)
    {
        try
        {
            return WordprocessingDocument.Open(path, isEditable: true);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            throw FileErrors.Classify(path, ex, word: true);
        }
    }
}
