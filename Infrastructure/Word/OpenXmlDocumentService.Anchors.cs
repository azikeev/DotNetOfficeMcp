using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Word;

/// <summary>R17-05/R17-06/R18-09: bookmark and complex-field boundaries must survive paragraph
/// deletion and cell text overwrites. A range that an operation would tear (one boundary removed,
/// the other kept) is rejected atomically; a bookmark covering the whole replaced visible text is
/// re-wrapped around the new text, a point bookmark keeps its adjacent pair.</summary>
public sealed partial class OpenXmlDocumentService
{
    /// <summary>Zero-based inclusive [first,last]. Rejects deleting one boundary of a bookmark or
    /// complex field while its partner survives outside the range. Nested text-box regions are
    /// excluded (own nodes only).</summary>
    private static void CheckParagraphDeletion(IReadOnlyList<Paragraph> paragraphs, int first, int last)
    {
        bool InRange(int i) => i >= first && i <= last;

        var starts = new Dictionary<string, List<int>>();
        var ends = new Dictionary<string, List<int>>();
        var fieldPairs = new List<(int Begin, int End)>();
        var fieldStack = new Stack<int>();

        for (var i = 0; i < paragraphs.Count; i++)
        {
            foreach (var n in OwnNodes(paragraphs[i]))
            {
                switch (n)
                {
                    case BookmarkStart bs when bs.Id?.Value is { } sid:
                        (starts.TryGetValue(sid, out var sl) ? sl : starts[sid] = []).Add(i);
                        break;
                    case BookmarkEnd be when be.Id?.Value is { } eid:
                        (ends.TryGetValue(eid, out var el) ? el : ends[eid] = []).Add(i);
                        break;
                    case FieldChar fc when fc.FieldCharType?.Value == FieldCharValues.Begin:
                        fieldStack.Push(i);
                        break;
                    case FieldChar fc when fc.FieldCharType?.Value == FieldCharValues.End && fieldStack.Count > 0:
                        fieldPairs.Add((fieldStack.Pop(), i));
                        break;
                }
            }
        }

        foreach (var id in starts.Keys.Union(ends.Keys))
        {
            var indices = (starts.TryGetValue(id, out var s) ? s : [])
                .Concat(ends.TryGetValue(id, out var e) ? e : []).ToList();
            if (indices.Any(InRange) && indices.Any(i => !InRange(i)))
            {
                throw OfficeMcpException.InvalidData(
                    $"удаление разрывает границы закладки {id}; операция невозможна");
            }
        }

        foreach (var (begin, end) in fieldPairs)
        {
            if (InRange(begin) != InRange(end))
            {
                throw OfficeMcpException.InvalidData(
                    "удаление разрывает границы сложного поля; операция невозможна");
            }
        }
    }

    private sealed record CellBookmarks(
        List<(OpenXmlElement Start, OpenXmlElement End)> Full,
        List<(OpenXmlElement Start, OpenXmlElement End)> Point);

    /// <summary>Collects the cell's own bookmark pairs (including hyperlink content) and classifies
    /// each against the non-hidden visible text, rejecting partial/external ranges. Markers are left
    /// in place: SetParagraphText keeps paired anchors inside hyperlinks (HasKeepableContent) and
    /// direct anchors survive the strip; only full bookmarks need repositioning afterwards.
    /// Call before SetParagraphText.</summary>
    private static CellBookmarks CollectCellBookmarks(List<Paragraph> paragraphs)
    {
        var starts = new Dictionary<string, (OpenXmlElement Elem, int Offset)>();
        var ends = new Dictionary<string, (OpenXmlElement Elem, int Offset)>();
        var visible = 0;

        foreach (var p in paragraphs)
        {
            foreach (var n in OwnNodes(p))
            {
                if (n is BookmarkStart bs && bs.Id?.Value is { } sid)
                {
                    starts[sid] = (n, visible);
                }
                else if (n is BookmarkEnd be && be.Id?.Value is { } eid)
                {
                    ends[eid] = (n, visible);
                }
                else if (TokenLength(n) > 0 && !IsHiddenNode(n))
                {
                    visible += TokenLength(n);
                }
            }
        }

        var full = new List<(OpenXmlElement, OpenXmlElement)>();
        var point = new List<(OpenXmlElement, OpenXmlElement)>();
        foreach (var id in starts.Keys.Union(ends.Keys))
        {
            if (!starts.TryGetValue(id, out var s) || !ends.TryGetValue(id, out var e))
            {
                throw OfficeMcpException.InvalidData(
                    $"диапазон закладки {id} пересекает границу ячейки; запись невозможна");
            }

            if (e.Offset < s.Offset)
            {
                throw OfficeMcpException.InvalidData(
                    $"некорректный порядок границ закладки {id}; запись невозможна");
            }

            var span = e.Offset - s.Offset;
            if (span == 0)
            {
                point.Add((s.Elem, e.Elem));
            }
            else if (s.Offset == 0 && e.Offset == visible)
            {
                full.Add((s.Elem, e.Elem));
            }
            else
            {
                throw OfficeMcpException.InvalidData(
                    $"закладка {id} покрывает часть заменяемого текста; запись невозможна");
            }
        }

        return new CellBookmarks(full, point);
    }

    /// <summary>Re-wraps the new text with full bookmarks: the overwrite appends the replacement run
    /// after the old end marker, so move the start before the content and the end to the very end.
    /// Point bookmarks keep their surviving position (inside a preserved hyperlink or in place).
    /// Call after the overwrite and comment rebind.</summary>
    private static void RebindBookmarks(Paragraph p, CellBookmarks bookmarks)
    {
        foreach (var (start, end) in bookmarks.Full)
        {
            start.Remove();
            end.Remove();
            if (p.ParagraphProperties is { } pp)
            {
                pp.InsertAfterSelf(start);
            }
            else
            {
                p.InsertAt(start, 0);
            }

            p.Append(end);
        }
    }

    private static bool IsHiddenNode(OpenXmlElement n)
    {
        var run = n.Ancestors<Run>().FirstOrDefault();
        return run?.RunProperties?.Vanish is { } v && (v.Val is null || v.Val.Value);
    }
}
