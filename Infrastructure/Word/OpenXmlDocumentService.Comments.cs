using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeDotNetMCP.Infrastructure.Io;
using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Word;

/// <summary>Comment anchors, markers and run splitting.</summary>
public sealed partial class OpenXmlDocumentService
{
    private const string DefaultCommentAuthor = "OfficeDotNetMCP";

    public WordCommentInfo[] GetComments(string path, int? paragraphIndex = null)
    {
        var full = ValidateExisting(path);
        using var doc = OpenRead(full);
        var main = GetMainPart(doc);
        var paras = main.Document!.Body!.Elements<Paragraph>().ToList();
        WordValidation.ValidateAnchorParagraph(paragraphIndex, paras.Count);

        var commentsPart = main.WordprocessingCommentsPart;
        if (commentsPart?.Comments is null)
        {
            return [];
        }

        // Pair markers by id across the whole document: a range may span paragraphs.
        var starts = new Dictionary<string, (int Index, int Offset)>();
        var ends = new Dictionary<string, (int Index, int Offset)>();
        for (var i = 0; i < paras.Count; i++)
        {
            foreach (var (id, start, end) in ParagraphCommentAnchors(paras[i]))
            {
                if (start >= 0)
                {
                    starts[id] = (i + 1, start);
                }
                if (end >= 0)
                {
                    ends[id] = (i + 1, end);
                }
            }
        }

        var result = new List<WordCommentInfo>();
        foreach (var comment in commentsPart.Comments.Elements<Comment>())
        {
            if (comment.Id?.Value is not { } id || !ends.TryGetValue(id, out var end) || !int.TryParse(id, out var numericId))
            {
                continue;
            }
            // An orphaned end (its start paragraph was deleted) reports CharStart = -1.
            var hasStart = starts.TryGetValue(id, out var start);
            var startIndex = hasStart ? start.Index : end.Index;
            var charStart = hasStart ? start.Offset : -1;
            if (paragraphIndex is not null && (paragraphIndex < startIndex || paragraphIndex > end.Index))
            {
                continue;
            }

            var text = string.Join("\n", comment.Elements<Paragraph>().Select(ExtractText));
            var date = comment.Date?.Value is { } d ? DocumentPropertyValues.ToIso(d) : null;
            result.Add(new WordCommentInfo(numericId, startIndex, charStart, end.Offset,
                comment.Author?.Value ?? "", date, text, end.Index));
        }

        return [.. result.OrderBy(c => c.ParagraphIndex).ThenBy(c => c.CharStart)];
    }

    public WordCommentResult SetComment(string path, int? paragraphIndex, int? charStart, int? charEnd,
        string? text, string? author = null, int? commentId = null)
    {
        WordValidation.ValidateCommentSpec(paragraphIndex, text, commentId);
        var full = ValidateExisting(path);
        EnsureNotWordLocked(full);

        return AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var main = GetMainPart(doc);
            var body = main.Document!.Body!;

            if (commentId is { } deleteId)
            {
                if (RemoveCommentById(main, deleteId.ToString(CultureInfo.InvariantCulture)))
                {
                    main.Document.Save();
                }
                return new WordCommentResult(null, false);
            }

            var paras = body.Elements<Paragraph>().ToList();
            WordValidation.ValidateAnchorParagraph(paragraphIndex, paras.Count);
            var p = paras[paragraphIndex!.Value - 1];
            var textLength = ExtractText(p).Length;
            var start = charStart ?? 0;
            var end = charEnd ?? textLength;
            WordValidation.ValidateCommentRange(start, end, textLength);

            // Replace semantics: drop comments anchored to exactly this range first.
            var replaced = false;
            foreach (var (id, s, e) in ParagraphCommentAnchors(p).Where(a => a.Start == start && a.End == end).ToList())
            {
                replaced |= RemoveCommentById(main, id);
            }

            if (string.IsNullOrEmpty(text))
            {
                if (replaced)
                {
                    main.Document.Save();
                }
                return new WordCommentResult(null, false);
            }

            var part = main.WordprocessingCommentsPart ?? main.AddNewPart<WordprocessingCommentsPart>();
            part.Comments ??= new Comments();
            var nextId = part.Comments.Elements<Comment>()
                .Select(c => int.TryParse(c.Id?.Value, out var n) ? n : 0).DefaultIfEmpty(0).Max() + 1;
            var idStr = nextId.ToString(CultureInfo.InvariantCulture);

            var authorName = string.IsNullOrEmpty(author) ? DefaultCommentAuthor : author;
            var comment = new Comment
            {
                Id = idStr,
                Author = authorName,
                Date = DateTime.UtcNow,
                Initials = InitialsOf(authorName),
            };
            foreach (var line in text!.Split('\n'))
            {
                var run = new Run();
                AppendText(run, line);
                comment.Append(new Paragraph(run));
            }
            part.Comments.Append(comment);
            part.Comments.Save();

            InsertCommentMarkers(p, start, end, idStr);
            main.Document.Save();
            return new WordCommentResult(nextId, true);
        }, word: true);
    }

    private static string InitialsOf(string author)
    {
        var parts = author.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        return string.Concat(parts.Take(3).Select(w => char.ToUpperInvariant(w[0])));
    }

    /// <summary>Comment id -> (start, end) char offsets within one paragraph; end is -1 when unpaired.</summary>
    private static List<(string Id, int Start, int End)> ParagraphCommentAnchors(Paragraph p)
    {
        var starts = new Dictionary<string, int>();
        var result = new List<(string, int, int)>();
        var offset = 0;
        foreach (var el in OwnNodes(p))
        {
            switch (el)
            {
                case CommentRangeStart crs when crs.Id?.Value is { } sid:
                    starts[sid] = offset;
                    break;
                case CommentRangeEnd cre when cre.Id?.Value is { } eid:
                    result.Add((eid, starts.TryGetValue(eid, out var s) ? s : -1, offset));
                    break;
                default:
                    offset += TokenLength(el);
                    break;
            }
        }
        foreach (var (id, s) in starts)
        {
            if (!result.Any(r => r.Item1 == id))
            {
                result.Add((id, s, -1));
            }
        }
        return result;
    }

    private static bool RemoveCommentById(MainDocumentPart main, string id)
    {
        var body = main.Document!.Body!;
        var found = false;
        foreach (var el in body.Descendants<CommentRangeStart>().Where(c => c.Id?.Value == id).ToList())
        {
            el.Remove();
            found = true;
        }
        foreach (var el in body.Descendants<CommentRangeEnd>().Where(c => c.Id?.Value == id).ToList())
        {
            el.Remove();
            found = true;
        }
        foreach (var cr in body.Descendants<CommentReference>().Where(c => c.Id?.Value == id).ToList())
        {
            var run = cr.Parent as Run;
            cr.Remove();
            if (run is not null && !run.ChildElements.Any(c => c is Text or TabChar or Break or CarriageReturn or Drawing))
            {
                run.Remove();
            }
            found = true;
        }

        var part = main.WordprocessingCommentsPart;
        var comment = part?.Comments?.Elements<Comment>().FirstOrDefault(c => c.Id?.Value == id);
        if (comment is not null)
        {
            comment.Remove();
            found = true;
        }
        if (part is not null && !(part.Comments?.Elements<Comment>().Any() ?? false))
        {
            main.DeletePart(part);
        }
        else
        {
            part?.Comments?.Save();
        }
        return found;
    }

    private static void InsertCommentMarkers(Paragraph p, int start, int end, string id)
    {
        // Insert the end marker first so the start offset (always <= end) stays valid.
        var endMarker = InsertCommentMarker(p, end, new CommentRangeEnd { Id = id });
        endMarker.InsertAfterSelf(new Run(new CommentReference { Id = id }));
        InsertCommentMarker(p, start, new CommentRangeStart { Id = id });
    }

    private static OpenXmlElement InsertCommentMarker(Paragraph p, int pos, OpenXmlElement marker)
    {
        var offset = 0;
        Run? lastRun = null;
        foreach (var el in OwnNodes(p))
        {
            var len = TokenLength(el);
            if (len == 0)
            {
                continue;
            }

            var run = el.Ancestors<Run>().First();
            if (offset == pos)
            {
                var firstContent = run.ChildElements.FirstOrDefault(c => c is not RunProperties);
                if (!ReferenceEquals(firstContent, el))
                {
                    run = SplitRunBefore(run, el);
                }
                return run.InsertBeforeSelf(marker);
            }
            if (offset < pos && pos < offset + len)
            {
                SplitRunAfterText(run, (Text)el, pos - offset);
                return run.InsertAfterSelf(marker);
            }

            offset += len;
            lastRun = run;
        }

        if (lastRun is not null)
        {
            return lastRun.InsertAfterSelf(marker);
        }
        if (p.ParagraphProperties is { } pp)
        {
            return pp.InsertAfterSelf(marker);
        }
        return p.PrependChild(marker);
    }

    private static Run SplitRunBefore(Run run, OpenXmlElement child)
    {
        var tail = new Run();
        if (run.RunProperties is { } rp)
        {
            tail.Append(rp.CloneNode(true));
        }
        var current = child;
        while (current is not null)
        {
            var next = current.NextSibling();
            current.Remove();
            tail.Append(current);
            current = next;
        }
        run.InsertAfterSelf(tail);
        return tail;
    }

    private static Run SplitRunAfterText(Run run, Text text, int localOffset)
    {
        var tail = new Run();
        if (run.RunProperties is { } rp)
        {
            tail.Append(rp.CloneNode(true));
        }
        var after = text.NextSibling();
        while (after is not null)
        {
            var next = after.NextSibling();
            after.Remove();
            tail.Append(after);
            after = next;
        }
        tail.Append(NewText(text.Text[localOffset..]));
        text.Text = text.Text[..localOffset];
        text.Space = SpaceProcessingModeValues.Preserve;
        run.InsertAfterSelf(tail);
        return tail;
    }
}
