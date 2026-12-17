using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeDotNetMCP.Infrastructure.Io;
using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Word;

/// <summary>Table create/read/write and cell text helpers.</summary>
public sealed partial class OpenXmlDocumentService
{
    // -----------------------------------------------------------------------
    // Stage 4.3: tables and images
    // -----------------------------------------------------------------------

    public CreateTableResult CreateTable(string path, string[][] data, int? paragraphIndex = null,
        bool hasHeader = false, string? style = null)
    {
        WordValidation.ValidateTableData(data);
        var tableStyle = WordValidation.NormalizeTableStyle(style);
        var full = ValidateExisting(path);
        EnsureNotWordLocked(full);

        return AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var main = GetMainPart(doc);
            var body = main.Document!.Body!;
            var paras = body.Elements<Paragraph>().ToList();
            WordValidation.ValidateAnchorParagraph(paragraphIndex, paras.Count);

            var table = BuildTable(data, hasHeader, tableStyle == "grid");
            InsertBodyElement(body, paras, paragraphIndex, table);
            EnsureParagraphAfterTable(body, table);

            main.Document.Save();
            var tableIndex = body.Elements<Table>().ToList().FindIndex(t => ReferenceEquals(t, table)) + 1;
            return new CreateTableResult(tableIndex, data.Length, data[0].Length);
        }, word: true);
    }

    public ReadTableResult ReadTable(string path, int tableIndex)
    {
        var full = ValidateExisting(path);
        using var doc = OpenRead(full);
        var body = GetMainPart(doc).Document!.Body!;
        var tables = body.Elements<Table>().ToList();
        WordValidation.ValidateTableIndex(tableIndex, tables.Count);

        var cells = tables[tableIndex - 1].Elements<TableRow>()
            .Select(row => row.Elements<TableCell>().Select(ReadCellText).ToArray())
            .ToArray();
        return new ReadTableResult(tableIndex, cells.Length, cells.Length == 0 ? 0 : cells.Max(r => r.Length), cells);
    }

    public WriteTableResult WriteTable(string path, int tableIndex, int? row = null, int? col = null,
        string? text = null, string[][]? appendRows = null)
    {
        var full = ValidateExisting(path);
        EnsureNotWordLocked(full);

        return AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var body = GetMainPart(doc).Document!.Body!;
            var tables = body.Elements<Table>().ToList();
            WordValidation.ValidateTableIndex(tableIndex, tables.Count);
            var table = tables[tableIndex - 1];
            var rows = table.Elements<TableRow>().ToList();
            var columns = rows.Count == 0 ? 0 : rows[0].Elements<TableCell>().Count();
            WordValidation.ValidateWriteTable(row, col, text, appendRows, rows.Count, columns);

            int appended = 0;
            if (appendRows is not null)
            {
                foreach (var cells in appendRows)
                {
                    table.Append(BuildTableRow(cells, bold: false, header: false));
                }
                appended = appendRows.Length;
            }
            else
            {
                var targetRow = rows[row!.Value - 1];
                var cells = targetRow.Elements<TableCell>().ToList();
                if (col > cells.Count)
                {
                    throw OfficeMcpException.InvalidData($"col {col} вне диапазона: в строке {row} {cells.Count} ячеек.");
                }
                SetCellText(cells[col!.Value - 1], text!);
            }

            GetMainPart(doc).Document!.Save();
            var newRows = table.Elements<TableRow>().ToList();
            return new WriteTableResult(tableIndex, newRows.Count,
                newRows.Count == 0 ? 0 : newRows[0].Elements<TableCell>().Count(),
                appendRows is not null ? "appendRows" : "cell", row, col, appended);
        }, word: true);
    }

    private static Table BuildTable(string[][] data, bool hasHeader, bool grid)
    {
        var columns = data[0].Length;
        var props = new TableProperties(new TableWidth { Type = TableWidthUnitValues.Pct, Width = "5000" });
        if (grid)
        {
            props.Append(new TableBorders(
                new TopBorder { Val = BorderValues.Single, Size = 4 },
                new LeftBorder { Val = BorderValues.Single, Size = 4 },
                new BottomBorder { Val = BorderValues.Single, Size = 4 },
                new RightBorder { Val = BorderValues.Single, Size = 4 },
                new InsideHorizontalBorder { Val = BorderValues.Single, Size = 4 },
                new InsideVerticalBorder { Val = BorderValues.Single, Size = 4 }));
        }

        var table = new Table(props);
        var gridWidth = (9355 / columns).ToString();
        table.Append(new TableGrid(Enumerable.Range(0, columns).Select(_ => new GridColumn { Width = gridWidth })));
        for (var r = 0; r < data.Length; r++)
        {
            table.Append(BuildTableRow(data[r], bold: hasHeader && r == 0, header: hasHeader && r == 0));
        }
        return table;
    }

    private static TableRow BuildTableRow(string[] cells, bool bold, bool header)
    {
        var row = new TableRow();
        if (header)
        {
            row.Append(new TableRowProperties(new TableHeader()));
        }
        foreach (var text in cells)
        {
            row.Append(new TableCell(
                new TableCellProperties(new TableCellWidth { Type = TableWidthUnitValues.Auto, Width = "0" }),
                BuildCellParagraph(text ?? "", bold)));
        }
        return row;
    }

    private static Paragraph BuildCellParagraph(string text, bool bold)
    {
        var run = new Run();
        if (bold)
        {
            run.Append(new RunProperties(new Bold()));
        }
        AppendText(run, text);
        return new Paragraph(run);
    }

    private static string ReadCellText(TableCell cell) =>
        string.Join("\n", CellReadableParagraphs(cell).Select(ExtractText));

    /// <summary>R15-02: the cell's readable paragraphs in document order — direct paragraphs and
    /// block content controls (recursively, including nested controls). R16-03: customXml blocks
    /// (w:customXml) are read the same way. Nested tables and text-box regions are separate surfaces
    /// and never join the cell text. A drawing-only paragraph adds no line of its own; a normal
    /// empty paragraph keeps its newline.</summary>
    private static IEnumerable<Paragraph> CellReadableParagraphs(TableCell cell)
    {
        foreach (var block in cell.ChildElements)
        {
            foreach (var p in ReadCellBlock(block, cell))
            {
                yield return p;
            }
        }
    }

    private static IEnumerable<Paragraph> ReadCellBlock(OpenXmlElement block, TableCell cell)
    {
        switch (block)
        {
            case Paragraph p:
                if (ExtractText(p).Length > 0 || !HasIndependentObject(p))
                {
                    yield return p;
                }

                break;
            case SdtBlock sdt:
                foreach (var child in sdt.ChildElements)
                {
                    if (child is SdtProperties)
                    {
                        continue;
                    }

                    if (child is SdtContentBlock content)
                    {
                        foreach (var inner in content.ChildElements)
                        {
                            foreach (var p in ReadCellBlock(inner, cell))
                            {
                                yield return p;
                            }
                        }
                    }
                    else if (BlockHasReplaceableContent(child))
                    {
                        throw UnreadableCellBlock(cell);
                    }
                }

                break;
            case CustomXmlBlock cxb:
                // CODE_REVIEW_16 R16-03: customXml blocks carry real text Word displays; surface
                // their paragraphs in document order (recursively through SDT/nested customXml).
                // A nested table yields nothing (separate surface); an unknown or typed inline
                // child with text is refused explicitly instead of silently hidden.
                foreach (var child in cxb.ChildElements)
                {
                    if (child is CustomXmlProperties)
                    {
                        continue;
                    }

                    if (child is Paragraph or SdtBlock or CustomXmlBlock or Table or OpenXmlUnknownElement)
                    {
                        foreach (var p in ReadCellBlock(child, cell))
                        {
                            yield return p;
                        }
                    }
                    else if (BlockHasReplaceableContent(child))
                    {
                        throw UnreadableCellBlock(cell);
                    }
                }

                break;
            case OpenXmlUnknownElement u when u.LocalName == "sdt":
                if (BlockHasReplaceableContent(u))
                {
                    throw UnreadableCellBlock(cell);
                }

                break;
            case OpenXmlUnknownElement u:
                // Word-form content the SDK could not type (e.g. a bare w:p or w:r): refuse
                // explicitly instead of silently hiding its text.
                if (BlockHasReplaceableContent(u))
                {
                    throw UnreadableCellBlock(cell);
                }

                break;
        }
    }

    private static OfficeMcpException UnreadableCellBlock(TableCell cell)
    {
        var row = cell.Ancestors<TableRow>().First();
        var table = row.Ancestors<Table>().First();
        var rowIndex = table.Elements<TableRow>().ToList().IndexOf(row) + 1;
        var colIndex = row.Elements<TableCell>().ToList().IndexOf(cell) + 1;
        return OfficeMcpException.InvalidData(
            $"неизвестный блочный элемент управления с текстом в ячейке таблицы (строка {rowIndex}, столбец {colIndex}); чтение невозможно");
    }

    /// <summary>R15-02: rejects a cell whose direct block children (block SDT, unknown w:sdt,
    /// nested table, …) carry replaceable content outside a text box: a cell overwrite cannot
    /// replace text inside a block control, so the write is refused before any mutation.</summary>
    private static void EnsureSupportedCellBlocks(TableCell cell)
    {
        foreach (var block in cell.ChildElements)
        {
            if (block is Paragraph or TableCellProperties)
            {
                continue;
            }

            if (BlockHasReplaceableContent(block))
            {
                throw OfficeMcpException.InvalidData(
                    "неподдерживаемый блочный элемент управления с заменяемым содержимым в ячейке таблицы; запись невозможна");
            }
        }
    }

    private static bool BlockHasReplaceableContent(OpenXmlElement block) =>
        block.Descendants<OpenXmlElement>().Any(n => (IsReplaceableText(n) || IsAnchorMarker(n)) && !IsInTextBox(n));

    private static bool IsInTextBox(OpenXmlElement n) =>
        n.Ancestors().Any(a => a is TextBoxContent || (a is OpenXmlUnknownElement u && u.LocalName == "txbxContent"));

    private static void SetCellText(TableCell cell, string text)
    {
        EnsureSupportedCellBlocks(cell);
        var paragraphs = cell.Elements<Paragraph>().ToList();
        if (paragraphs.Count == 0)
        {
            cell.Append(BuildCellParagraph(text, bold: false));
            return;
        }

        // A complex field must stay within one paragraph; overwriting across a boundary would
        // orphan its markers. Reject before mutating (the caller wraps this in an atomic edit).
        EnsureFieldsWithinParagraphs(paragraphs);

        // R16-04: one cell-wide decision for the first paragraph — an own field/hyperlink OR any
        // hidden text forces a full strip; the guard and the write branch must agree.
        var visibility = AnalyzeCellTextVisibility(paragraphs);
        var firstFull = RequiresFullTextReplacement(paragraphs[0]) || visibility.HasHidden;
        EnsureSupportedCellContent(paragraphs, firstFull);
        var comments = CollectCellComments(paragraphs);
        var bookmarks = CollectCellBookmarks(paragraphs);

        // Same semantics as replace_text: text nodes keep their formatting.
        SetParagraphText(paragraphs[0], text, visibility, firstFull);

        // Independent drawings and paired anchors in extra paragraphs are migrated into the first
        // paragraph in source order, keeping their wrappers and relationships; the emptied
        // paragraphs are removed only afterwards.
        foreach (var extra in paragraphs.Skip(1))
        {
            foreach (var child in extra.ChildElements.ToList())
            {
                if (child is ParagraphProperties)
                {
                    continue;
                }
                if (HasIndependentObject(child) || IsAnchor(child) || HasCommentReference(child, extra))
                {
                    StripReplaceableText(child, extra);
                    child.Remove();
                    paragraphs[0].Append(child);
                }
            }
            extra.Remove();
        }

        RebindComments(paragraphs[0], comments);
        RebindBookmarks(paragraphs[0], bookmarks);
    }

    private static bool IsAnchor(OpenXmlElement el) =>
        el is BookmarkStart or BookmarkEnd or CommentRangeStart or CommentRangeEnd;

    private sealed record CellComment(OpenXmlElement Element, string Id, int Kind);

    private sealed record CellComments(List<CellComment> Markers, HashSet<string> NonPoint);

    /// <summary>R14-04: collects the cell's own comment markers (nested text-box content excluded)
    /// and classifies each range as point or non-empty. Rejects a range that crosses the cell
    /// boundary or a duplicated marker before any mutation.</summary>
    private static CellComments CollectCellComments(List<Paragraph> paragraphs)
    {
        const string wns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        var markers = new List<CellComment>();
        var open = new HashSet<string>();
        var nonPoint = new HashSet<string>();
        foreach (var p in paragraphs)
        {
            foreach (var n in p.Descendants<OpenXmlElement>())
            {
                if (!ReferenceEquals(NearestParagraphBoundary(n), p))
                {
                    continue;
                }

                switch (n)
                {
                    case CommentRangeStart s:
                        markers.Add(new CellComment(n, s.Id?.Value ?? "", 0));
                        open.Add(s.Id?.Value ?? "");
                        break;
                    case CommentRangeEnd e:
                        markers.Add(new CellComment(n, e.Id?.Value ?? "", 1));
                        open.Remove(e.Id?.Value ?? "");
                        break;
                    case CommentReference r:
                        markers.Add(new CellComment(n, r.Id?.Value ?? "", 2));
                        break;
                    case OpenXmlUnknownElement u:
                        var kind = u.LocalName switch
                        {
                            "commentRangeStart" => 0,
                            "commentRangeEnd" => 1,
                            "commentReference" => 2,
                            _ => -1,
                        };
                        if (kind < 0)
                        {
                            break;
                        }

                        var uid = u.GetAttribute("id", wns).Value ?? "";
                        markers.Add(new CellComment(n, uid, kind));
                        if (kind == 0)
                        {
                            open.Add(uid);
                        }
                        else if (kind == 1)
                        {
                            open.Remove(uid);
                        }

                        break;
                    default:
                        if (open.Count > 0 && IsVisibleText(n))
                        {
                            foreach (var id in open)
                            {
                                nonPoint.Add(id);
                            }
                        }

                        break;
                }
            }
        }

        foreach (var g in markers.GroupBy(m => m.Id))
        {
            if (g.Count(m => m.Kind == 0) != 1 || g.Count(m => m.Kind == 1) != 1)
            {
                throw OfficeMcpException.InvalidData(
                    $"диапазон комментария {g.Key} пересекает границу ячейки или продублирован; запись невозможна");
            }
        }

        return new CellComments(markers, nonPoint);
    }

    private static bool IsVisibleText(OpenXmlElement n) =>
        (n is Text t && t.Text.Length > 0) || n is TabChar or Break or CarriageReturn
        || (n is OpenXmlUnknownElement u && u.LocalName is "t" or "tab" or "br" or "cr");

    /// <summary>Rebinds every comment to the whole new text: non-empty range starts before New,
    /// ends and references after New (same-kind source order preserved); a point comment keeps its
    /// adjacent start/end pair. Each marker is moved exactly once; a reference is wrapped in a run
    /// because w:commentReference is run-level content.</summary>
    private static void RebindComments(Paragraph p, CellComments comments)
    {
        if (comments.Markers.Count == 0)
        {
            return;
        }

        foreach (var m in comments.Markers)
        {
            m.Element.Remove();
        }

        var endsById = comments.Markers.Where(m => m.Kind == 1).ToDictionary(m => m.Id, m => m.Element);
        OpenXmlElement? cursor = p.ParagraphProperties;
        foreach (var m in comments.Markers.Where(m => m.Kind == 0 && comments.NonPoint.Contains(m.Id)))
        {
            if (cursor is null)
            {
                p.InsertAt(m.Element, 0);
            }
            else
            {
                p.InsertAfter(m.Element, cursor);
            }

            cursor = m.Element;
        }

        foreach (var m in comments.Markers.Where(m => m.Kind == 1 && comments.NonPoint.Contains(m.Id)))
        {
            p.Append(m.Element);
        }

        foreach (var m in comments.Markers.Where(m => m.Kind == 0 && !comments.NonPoint.Contains(m.Id)))
        {
            p.Append(m.Element);
            p.Append(endsById[m.Id]);
        }

        foreach (var m in comments.Markers.Where(m => m.Kind == 2))
        {
            p.Append(new Run(m.Element));
        }
    }

    /// <summary>R14-03: rejects unsupported wrappers (e.g. w:sdt) whose own replaceable content
    /// would silently survive a cell overwrite. The first paragraph uses the cell-wide decision
    /// (own field/hyperlink OR any hidden text, R16-04): when it forces a full strip, typed
    /// replaceable content in wrappers is rejected too; otherwise only unknown (Word-form)
    /// content is rejected there. Extra paragraphs always get the full check.</summary>
    private static void EnsureSupportedCellContent(List<Paragraph> paragraphs, bool firstParagraphFullStrip)
    {
        for (var i = 0; i < paragraphs.Count; i++)
        {
            var p = paragraphs[i];
            var fullStrip = i > 0 || firstParagraphFullStrip;
            foreach (var child in p.ChildElements)
            {
                if (child is ParagraphProperties or Run or SimpleField or Hyperlink
                    or BookmarkStart or BookmarkEnd or CommentRangeStart or CommentRangeEnd)
                {
                    continue;
                }

                var lost = fullStrip
                    ? HasOwnReplaceableContent(child, p)
                    : HasOwnUnknownReplaceableContent(child, p);
                if (lost)
                {
                    throw OfficeMcpException.InvalidData(
                        "неподдерживаемая обёртка с заменяемым содержимым в ячейке таблицы; запись невозможна");
                }
            }
        }
    }

    /// <summary>Rejects a cell whose complex field spans a paragraph boundary: the running
    /// begin/end depth must return to zero at the end of every direct paragraph.</summary>
    private static void EnsureFieldsWithinParagraphs(List<Paragraph> paragraphs)
    {
        var depth = 0;
        foreach (var p in paragraphs)
        {
            foreach (var fc in p.Descendants<FieldChar>()
                         .Where(f => ReferenceEquals(f.Ancestors<Paragraph>().FirstOrDefault(), p)))
            {
                if (fc.FieldCharType?.Value == FieldCharValues.Begin)
                {
                    depth++;
                }
                else if (fc.FieldCharType?.Value == FieldCharValues.End)
                {
                    depth--;
                }
            }

            if (depth != 0)
            {
                throw OfficeMcpException.InvalidData(
                    "поле пересекает границу абзаца в ячейке таблицы; запись невозможна");
            }
        }
    }

    private static void InsertBodyElement(Body body, List<Paragraph> paras, int? paragraphIndex, OpenXmlElement element)
    {
        if (paragraphIndex is { } index)
        {
            body.InsertAfter(element, paras[index - 1]);
        }
        else
        {
            var sectPr = body.Elements<SectionProperties>().FirstOrDefault();
            if (sectPr is not null)
            {
                body.InsertBefore(element, sectPr);
            }
            else
            {
                body.Append(element);
            }
        }
    }

    /// <summary>Word requires a paragraph after a table at the body end or before another table.</summary>
    private static void EnsureParagraphAfterTable(Body body, Table table)
    {
        var next = table.NextSibling();
        if (next is null)
        {
            body.Append(new Paragraph());
        }
        else if (next is SectionProperties or Table)
        {
            body.InsertBefore(new Paragraph(), next);
        }
    }
}
