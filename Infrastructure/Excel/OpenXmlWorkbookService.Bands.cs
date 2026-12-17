using System.Globalization;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Excel;

/// <summary>CODE_REVIEW_18 R18-02/R18-03/R18-06: a single pair of band-edit helpers shared by row/column
/// insert/delete, table-header generation and table-row growth. CheckBandEdit classifies every object
/// the band touches and refuses unresolvable intersections before any mutation; ApplyBandEdit then
/// shifts whole tables, autofilters, hyperlinks, notes and formula-group references, removing objects
/// the band deletes (and their orphaned relationships).</summary>
public sealed partial class OpenXmlWorkbookService
{
    private static int AxisStart(RangeRef bounds, bool rows) => rows ? bounds.Start.Row : bounds.Start.Column;
    private static int AxisEnd(RangeRef bounds, bool rows) => rows ? bounds.End.Row : bounds.End.Column;

    private static string AxisNoun(bool rows) => rows ? "строки" : "столбца";

    /// <summary>Throws InvalidData when the band [start, start+count-1] cuts an object that cannot be
    /// shifted or removed wholesale. growingTable is the one table allowed to grow (AddTableRow).</summary>
    private static void CheckBandEdit(WorksheetPart part, bool rows, bool insert, int start, int count, Table? growingTable = null)
    {
        var end = start + count - 1;
        var worksheet = part.Worksheet!;

        foreach (var table in TablesOnSheet(part))
        {
            if (ReferenceEquals(table, growingTable))
            {
                continue;
            }

            var bounds = RangeRef.Parse(table.Reference!.Value!);
            CheckRectIntersection(AxisStart(bounds, rows), AxisEnd(bounds, rows), rows, insert, start, end,
                $"таблицей '{table.Name}'");
        }

        foreach (var merge in worksheet.GetFirstChild<MergeCells>()?.Elements<MergeCell>() ?? [])
        {
            var bounds = RangeRef.Parse(merge.Reference!);
            CheckRectIntersection(AxisStart(bounds, rows), AxisEnd(bounds, rows), rows, insert, start, end,
                $"объединением ячеек '{merge.Reference}'");
        }

        var sheetData = worksheet.GetFirstChild<SheetData>();
        if (sheetData is not null)
        {
            var groups = new Dictionary<uint, (int Min, int Max)>();
            foreach (var cell in sheetData.Elements<Row>().SelectMany(r => r.Elements<Cell>()))
            {
                if (cell.CellFormula is not { } f || string.IsNullOrEmpty(cell.CellReference?.Value))
                {
                    continue;
                }

                var pos = CellRef.Parse(cell.CellReference.Value!);
                var axis = rows ? pos.Row : pos.Column;

                if (f.FormulaType?.Value == CellFormulaValues.Array && f.Reference?.Value is { } arrayRef)
                {
                    var bounds = RangeRef.Parse(arrayRef);
                    CheckRectIntersection(AxisStart(bounds, rows), AxisEnd(bounds, rows), rows, insert, start, end,
                        $"массивной формулой '{arrayRef}'");
                }

                if (f.SharedIndex is { } si)
                {
                    var key = si.Value;
                    if (groups.TryGetValue(key, out var span))
                    {
                        groups[key] = (Math.Min(span.Min, axis), Math.Max(span.Max, axis));
                    }
                    else
                    {
                        groups[key] = (axis, axis);
                    }
                }
            }

            foreach (var (si, span) in groups)
            {
                CheckRectIntersection(span.Min, span.Max, rows, insert, start, end,
                    $"группой общих формул (si={si})");
            }
        }

        foreach (var validation in worksheet.Elements<DataValidation>())
        {
            foreach (var range in (validation.SequenceOfReferences?.InnerText ?? "").Split(' ', StringSplitOptions.RemoveEmptyEntries))
            {
                var bounds = RangeRef.Parse(range);
                CheckRectIntersection(AxisStart(bounds, rows), AxisEnd(bounds, rows), rows, insert, start, end,
                    $"проверкой ввода '{range}'");
            }
        }

        foreach (var cf in worksheet.Elements<ConditionalFormatting>())
        {
            foreach (var range in (cf.SequenceOfReferences?.InnerText ?? "").Split(' ', StringSplitOptions.RemoveEmptyEntries))
            {
                var bounds = RangeRef.Parse(range);
                CheckRectIntersection(AxisStart(bounds, rows), AxisEnd(bounds, rows), rows, insert, start, end,
                    $"условным форматированием '{range}'");
            }
        }

        if (worksheet.GetFirstChild<Drawing>() is not null || worksheet.GetFirstChild<LegacyDrawing>() is not null)
        {
            var used = sheetData is null ? null : ComputeUsedRange(sheetData);
            var lo = used is { } range ? rows ? range.Start.Row : range.Start.Column : int.MaxValue;
            var hi = used is { } span ? rows ? span.End.Row : span.End.Column : 0;

            // A note is recorded in the comments part and anchored by a VML shape, never in
            // sheetData, so a note on an empty cell is invisible to the used range.
            foreach (var comment in part.WorksheetCommentsPart?.Comments?.GetFirstChild<CommentList>()?.Elements<Comment>() ?? [])
            {
                if (string.IsNullOrEmpty(comment.Reference?.Value))
                {
                    continue;
                }

                var pos = CellRef.Parse(comment.Reference.Value!);
                var axis = rows ? pos.Row : pos.Column;
                lo = Math.Min(lo, axis);
                hi = Math.Max(hi, axis);
            }

            // A drawing anchored on empty cells is invisible to the used range as well.
            if (DrawingAnchorBounds(part, rows) is { } anchors)
            {
                lo = Math.Min(lo, anchors.Lo);
                hi = Math.Max(hi, anchors.Hi);
            }

            if (hi > 0 && (insert ? start <= hi : start <= hi && end >= lo))
            {
                throw OfficeMcpException.InvalidData(
                    $"сдвиг {AxisNoun(rows)} пересекает якоря рисунков/примечаний; выполните операцию в Live-режиме");
            }
        }
    }

    private static readonly XNamespace DrawingNs = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";

    /// <summary>R19-T04: the axis span covered by every drawing and VML anchor on the sheet, or null when
    /// the sheet carries none. An anchor whose cells cannot be resolved refuses the edit instead of
    /// silently shifting the drawing away from what it was drawn over.</summary>
    private static (int Lo, int Hi)? DrawingAnchorBounds(WorksheetPart part, bool rows)
    {
        var lo = int.MaxValue;
        var hi = 0;

        void Extend(int from, int to)
        {
            lo = Math.Min(lo, Math.Min(from, to));
            hi = Math.Max(hi, Math.Max(from, to));
        }

        var drawing = part.Worksheet!.GetFirstChild<Drawing>();
        if (drawing?.Id?.Value is { Length: > 0 } drawingId && part.GetPartById(drawingId) is DrawingsPart drawings)
        {
            XDocument xml;
            using (var read = drawings.GetStream(FileMode.Open))
            {
                xml = XDocument.Load(read);
            }

            foreach (var anchor in xml.Root?.Elements() ?? [])
            {
                // absoluteAnchor is positioned in EMU from the sheet corner, so it has no cell to shift.
                if (anchor.Name.LocalName is not ("twoCellAnchor" or "oneCellAnchor"))
                {
                    throw UnparsableAnchor();
                }

                var from = DrawingAxis(anchor.Element(DrawingNs + "from"), rows);
                var to = anchor.Name.LocalName == "twoCellAnchor"
                    ? DrawingAxis(anchor.Element(DrawingNs + "to"), rows)
                    : from;
                if (from is not { } first || to is not { } last)
                {
                    throw UnparsableAnchor();
                }

                Extend(first, last);
            }
        }

        if (NoteVmlPart(part) is { } vml)
        {
            XDocument xml;
            using (var read = vml.GetStream(FileMode.Open))
            {
                xml = XDocument.Load(read);
            }

            foreach (var shape in xml.Descendants(VmlNs + "shape"))
            {
                var client = shape.Elements(ExcelNs + "ClientData").FirstOrDefault();
                if (client is null)
                {
                    throw UnparsableAnchor();
                }

                var anchorValues = VmlAnchorValues(client);

                // A note is anchored to its cell; the shape rectangle around it is only the tooltip box.
                if ((string?)client.Attribute("ObjectType") == "Note")
                {
                    var cellAxis = VmlClientAxis(client, rows) ?? (anchorValues is { } note ? note[rows ? 2 : 0] + 1 : (int?)null);
                    if (cellAxis is not { } noteAxis)
                    {
                        throw UnparsableAnchor();
                    }

                    Extend(noteAxis, noteAxis);
                    continue;
                }

                if (anchorValues is { } span)
                {
                    Extend(span[rows ? 2 : 0] + 1, span[rows ? 6 : 4] + 1);
                    continue;
                }

                if (VmlClientAxis(client, rows) is not { } axis)
                {
                    throw UnparsableAnchor();
                }

                Extend(axis, axis);
            }
        }

        return hi > 0 ? (lo, hi) : null;
    }

    private static OfficeMcpException UnparsableAnchor() => OfficeMcpException.InvalidData(
        "якорь рисунка на листе не задаёт ячейки; выполните операцию в Live-режиме");

    private static int? DrawingAxis(XElement? marker, bool rows)
        => marker?.Element(DrawingNs + (rows ? "row" : "col")) is { } value
            && int.TryParse(value.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var axis)
            && axis >= 0
            ? axis + 1
            : null;

    private static int? VmlClientAxis(XElement client, bool rows)
        => client.Element(ExcelNs + (rows ? "Row" : "Column")) is { } value
            && int.TryParse(value.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var axis)
            && axis >= 0
            ? axis + 1
            : null;

    /// <summary>x:Anchor holds eight numbers: left column, its offset, top row, its offset, then the
    /// right column, its offset, bottom row and its offset.</summary>
    private static int[]? VmlAnchorValues(XElement client)
    {
        if (client.Element(ExcelNs + "Anchor")?.Value is not { Length: > 0 } text)
        {
            return null;
        }

        var pieces = text.Split(',');
        if (pieces.Length != 8)
        {
            throw UnparsableAnchor();
        }

        var values = new int[8];
        for (var i = 0; i < pieces.Length; i++)
        {
            if (!int.TryParse(pieces[i].Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out values[i]) || values[i] < 0)
            {
                throw UnparsableAnchor();
            }
        }

        return values;
    }

    private static void CheckRectIntersection(int os, int oe, bool rows, bool insert, int start, int end, string objectLabel)
    {
        if (insert)
        {
            // Insertion strictly inside the object splits it; at/after its start shifts it whole.
            if (os < start && oe >= start)
            {
                throw OfficeMcpException.InvalidData(
                    $"вставка {AxisNoun(rows)} попадает внутрь {objectLabel}; выполните операцию в Live-режиме");
            }

            return;
        }

        var overlaps = os <= end && oe >= start;
        var whollyInside = os >= start && oe <= end;
        if (overlaps && !whollyInside)
        {
            throw OfficeMcpException.InvalidData(
                $"удаление {AxisNoun(rows)} частично пересекает {objectLabel}; выполните операцию в Live-режиме");
        }
    }

    /// <summary>Shifts/removes the non-cell objects after CheckBandEdit has approved the band. Cell,
    /// merge and column-definition shifts are handled by the caller (ShiftCells/ShiftMerges/...).</summary>
    private static void ApplyBandEdit(WorksheetPart part, bool rows, bool insert, int start, int count, Table? growingTable = null)
    {
        var end = start + count - 1;
        var worksheet = part.Worksheet!;

        foreach (var table in TablesOnSheet(part).ToList())
        {
            if (ReferenceEquals(table, growingTable))
            {
                continue;
            }

            var bounds = RangeRef.Parse(table.Reference!.Value!);
            var os = AxisStart(bounds, rows);
            var oe = AxisEnd(bounds, rows);

            if (!insert && os >= start && oe <= end)
            {
                RemoveTable(part, table);
                continue;
            }

            var shift = insert ? (os >= start ? count : 0) : (os > end ? -count : 0);
            if (shift != 0)
            {
                ShiftTableAxis(table, rows, shift);
            }
        }

        ShiftHyperlinks(part, rows, insert, start, end, count);
        ShiftComments(part, rows, insert, start, end, count);
        ShiftFormulaGroupReferences(worksheet, rows, insert, start, end, count);
        ShiftRangeList(worksheet.Elements<DataValidation>().ToList(), rows, insert, start, end, count,
            v => v.SequenceOfReferences?.InnerText, (v, s) => v.SequenceOfReferences = new ListValue<StringValue> { InnerText = s });
        ShiftRangeList(worksheet.Elements<ConditionalFormatting>().ToList(), rows, insert, start, end, count,
            c => c.SequenceOfReferences?.InnerText, (c, s) => c.SequenceOfReferences = new ListValue<StringValue> { InnerText = s });
    }

    private static void ShiftTableAxis(Table table, bool rows, int shift)
    {
        var bounds = RangeRef.Parse(table.Reference!.Value!);
        var shifted = rows
            ? new RangeRef(new CellRef(bounds.Start.Row + shift, bounds.Start.Column), new CellRef(bounds.End.Row + shift, bounds.End.Column))
            : new RangeRef(new CellRef(bounds.Start.Row, bounds.Start.Column + shift), new CellRef(bounds.End.Row, bounds.End.Column + shift));
        table.Reference = shifted.Address;
        if (table.GetFirstChild<AutoFilter>() is { } autoFilter)
        {
            var filterBounds = RangeRef.Parse(autoFilter.Reference!.Value!);
            var filterShifted = rows
                ? new RangeRef(new CellRef(filterBounds.Start.Row + shift, filterBounds.Start.Column), new CellRef(filterBounds.End.Row + shift, filterBounds.End.Column))
                : new RangeRef(new CellRef(filterBounds.Start.Row, filterBounds.Start.Column + shift), new CellRef(filterBounds.End.Row, filterBounds.End.Column + shift));
            autoFilter.Reference = filterShifted.Address;
        }

        table.Save();
    }

    private static void RemoveTable(WorksheetPart part, Table table)
    {
        var worksheet = part.Worksheet!;
        var tableParts = worksheet.GetFirstChild<TableParts>();
        if (tableParts is not null)
        {
            foreach (var tp in tableParts.Elements<TablePart>().ToList())
            {
                if (part.GetPartById(tp.Id!) is TableDefinitionPart tdp && ReferenceEquals(tdp.Table, table))
                {
                    tp.Remove();
                    part.DeletePart(tdp);
                }
            }

            if (tableParts.HasChildren)
            {
                tableParts.Count = (uint)tableParts.ChildElements.Count;
            }
            else
            {
                tableParts.Remove();
            }
        }
    }

    private static void ShiftHyperlinks(WorksheetPart part, bool rows, bool insert, int start, int end, int count)
    {
        var worksheet = part.Worksheet!;
        var hyperlinks = worksheet.GetFirstChild<Hyperlinks>();
        if (hyperlinks is null)
        {
            return;
        }

        foreach (var hyperlink in hyperlinks.Elements<Hyperlink>().ToList())
        {
            if (string.IsNullOrEmpty(hyperlink.Reference?.Value))
            {
                continue;
            }

            var pos = CellRef.Parse(hyperlink.Reference.Value!);
            var axis = rows ? pos.Row : pos.Column;

            if (!insert && axis >= start && axis <= end)
            {
                if (hyperlink.Id?.Value is { Length: > 0 } relId
                    && !hyperlinks.Elements<Hyperlink>().Any(h => !ReferenceEquals(h, hyperlink) && h.Id?.Value == relId))
                {
                    part.DeleteReferenceRelationship(relId);
                }

                hyperlink.Remove();
                continue;
            }

            var shift = insert ? (axis >= start ? count : 0) : (axis > end ? -count : 0);
            if (shift != 0)
            {
                hyperlink.Reference = rows
                    ? new CellRef(pos.Row + shift, pos.Column).Address
                    : new CellRef(pos.Row, pos.Column + shift).Address;
            }
        }

        if (hyperlinks.HasChildren)
        {
            return;
        }

        hyperlinks.Remove();
    }

    private static void ShiftComments(WorksheetPart part, bool rows, bool insert, int start, int end, int count)
    {
        var commentsPart = part.WorksheetCommentsPart;
        if (commentsPart is null)
        {
            return;
        }

        var commentList = commentsPart.Comments!.GetFirstChild<CommentList>();
        if (commentList is null)
        {
            return;
        }

        var changed = false;
        foreach (var comment in commentList.Elements<Comment>().ToList())
        {
            if (string.IsNullOrEmpty(comment.Reference?.Value))
            {
                continue;
            }

            var pos = CellRef.Parse(comment.Reference.Value!);
            var axis = rows ? pos.Row : pos.Column;

            if (!insert && axis >= start && axis <= end)
            {
                comment.Remove();
                changed = true;
                continue;
            }

            var shift = insert ? (axis >= start ? count : 0) : (axis > end ? -count : 0);
            if (shift != 0)
            {
                comment.Reference = rows
                    ? new CellRef(pos.Row + shift, pos.Column).Address
                    : new CellRef(pos.Row, pos.Column + shift).Address;
                changed = true;
            }
        }

        if (changed)
        {
            commentsPart.Comments!.Save();
        }
    }

    private static void ShiftFormulaGroupReferences(Worksheet worksheet, bool rows, bool insert, int start, int end, int count)
    {
        var sheetData = worksheet.GetFirstChild<SheetData>();
        if (sheetData is null)
        {
            return;
        }

        foreach (var cell in sheetData.Elements<Row>().SelectMany(r => r.Elements<Cell>()))
        {
            if (cell.CellFormula is not { } f || f.Reference?.Value is not { } reference)
            {
                continue;
            }

            var isArray = f.FormulaType?.Value == CellFormulaValues.Array;
            var isSharedMaster = f.SharedIndex is not null && !string.IsNullOrEmpty(f.Text);
            if (!isArray && !isSharedMaster)
            {
                continue;
            }

            var bounds = RangeRef.Parse(reference);
            var os = AxisStart(bounds, rows);
            var shift = insert ? (os >= start ? count : 0) : (os > end ? -count : 0);
            if (shift == 0)
            {
                continue;
            }

            var shifted = rows
                ? new RangeRef(new CellRef(bounds.Start.Row + shift, bounds.Start.Column), new CellRef(bounds.End.Row + shift, bounds.End.Column))
                : new RangeRef(new CellRef(bounds.Start.Row, bounds.Start.Column + shift), new CellRef(bounds.End.Row, bounds.End.Column + shift));
            f.Reference = shifted.Address;
        }
    }

    private static void ShiftRangeList<T>(List<T> elements, bool rows, bool insert, int start, int end, int count,
        Func<T, string?> get, Action<T, string> set)
        where T : OpenXmlElement
    {
        foreach (var element in elements)
        {
            var raw = get(element);
            if (string.IsNullOrEmpty(raw))
            {
                continue;
            }

            var kept = new List<string>();
            foreach (var range in raw.Split(' ', StringSplitOptions.RemoveEmptyEntries))
            {
                var bounds = RangeRef.Parse(range);
                var os = AxisStart(bounds, rows);
                var oe = AxisEnd(bounds, rows);

                if (!insert && os >= start && oe <= end)
                {
                    continue;
                }

                var shift = insert ? (os >= start ? count : 0) : (os > end ? -count : 0);
                if (shift == 0)
                {
                    kept.Add(range);
                    continue;
                }

                var shifted = rows
                    ? new RangeRef(new CellRef(bounds.Start.Row + shift, bounds.Start.Column), new CellRef(bounds.End.Row + shift, bounds.End.Column))
                    : new RangeRef(new CellRef(bounds.Start.Row, bounds.Start.Column + shift), new CellRef(bounds.End.Row, bounds.End.Column + shift));
                kept.Add(shifted.Address);
            }

            if (kept.Count == 0)
            {
                element.Remove();
            }
            else
            {
                set(element, string.Join(" ", kept));
            }
        }
    }

    /// <summary>Appending a table row (no totals) writes straight into the target row, so it must not collide
    /// with existing data, a neighbouring table or a merge. Refuse atomically rather than overwrite them.</summary>
    private static void CheckAddRowTarget(WorksheetPart wsPart, SheetData sheetData, RangeRef target, Table self)
    {
        foreach (var cell in sheetData.Elements<Row>().SelectMany(r => r.Elements<Cell>()))
        {
            if (cell.CellReference?.Value is not { } cr || !CellRef.TryParse(cr, out var addr) || !Inside(target, addr))
            {
                continue;
            }

            if (cell.CellFormula is not null || !string.IsNullOrEmpty(cell.InnerText))
            {
                throw OfficeMcpException.InvalidData(
                    $"строка {target.Start.Row} уже занята; освободите её или выполните операцию в Live-режиме");
            }
        }

        foreach (var table in TablesOnSheet(wsPart))
        {
            if (ReferenceEquals(table, self))
            {
                continue;
            }

            if (Overlaps(RangeRef.Parse(table.Reference!.Value!), target))
            {
                throw OfficeMcpException.InvalidData(
                    $"новая строка пересекается с таблицей '{table.Name?.Value}'; выполните операцию в Live-режиме");
            }
        }

        foreach (var merge in wsPart.Worksheet!.GetFirstChild<MergeCells>()?.Elements<MergeCell>() ?? [])
        {
            if (merge.Reference?.Value is { } mr && Overlaps(RangeRef.Parse(mr), target))
            {
                throw OfficeMcpException.InvalidData(
                    "новая строка пересекает объединение ячеек; выполните операцию в Live-режиме");
            }
        }
    }
}
