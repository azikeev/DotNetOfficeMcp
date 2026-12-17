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
    private static List<Action> CheckBandEdit(WorksheetPart part, bool rows, bool insert, int start, int count, Table? growingTable = null)
    {
        var end = start + count - 1;
        var worksheet = part.Worksheet!;

        if (insert)
        {
            CheckSheetLimits(part, rows, start, count);
        }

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

                // A What-If table stores its input addresses separately from the result range.
                if (f.FormulaType?.Value == CellFormulaValues.DataTable)
                {
                    foreach (var address in new[] { f.Reference?.Value, f.R1?.Value, f.R2?.Value })
                    {
                        if (address is not null && AxisEnd(RangeRef.Parse(address), rows) >= start)
                        {
                            throw OfficeMcpException.InvalidData(
                                $"сдвиг затрагивает таблицу подстановки {f.Reference} или её входные ячейки; используйте Live-режим");
                        }
                    }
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

        foreach (var validation in DataValidationRules(worksheet))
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

        // A surviving sheet filter needs its header and all filtered columns.
        AutoFilter? removedFilter = null;
        if (worksheet.GetFirstChild<AutoFilter>() is { } sheetFilter && sheetFilter.Reference?.Value is { } filterReference)
        {
            var filter = RangeRef.Parse(filterReference);
            var (newStart, newEnd) = ShiftSpan(AxisStart(filter, rows), AxisEnd(filter, rows), insert, start, end, count);
            var filterGone = !insert && (rows ? newEnd <= newStart : newEnd < newStart);
            if (filterGone) removedFilter = sheetFilter;
            if (!insert && !filterGone)
            {
                if (rows && start <= filter.Start.Row && end >= filter.Start.Row)
                {
                    throw OfficeMcpException.InvalidData(
                        "удаление затрагивает строку заголовков автофильтра; выполните операцию в Live-режиме");
                }

                if (!rows)
                {
                    foreach (var column in sheetFilter.Elements<FilterColumn>())
                    {
                        var absolute = filter.Start.Column + (int)(column.ColumnId?.Value ?? 0);
                        if (absolute >= start && absolute <= end)
                        {
                            throw OfficeMcpException.InvalidData(
                                "удаление затрагивает отфильтрованный столбец автофильтра; выполните операцию в Live-режиме");
                        }
                    }
                }
            }
        }

        if (worksheet.GetFirstChild<Drawing>() is not null || worksheet.GetFirstChild<LegacyDrawing>() is not null)
        {
            // R20-06: hi is the last anchored position only — never the end of the data range. Any edit
            // starting at or before it moves an object the shift cannot carry (anchors are not rewritten),
            // including a deletion wholly before the object; an edit strictly after the last anchor is safe.
            var hi = 0;

            // A note is recorded in the comments part and anchored by a VML shape, never in
            // sheetData, so a note on an empty cell is invisible to the used range.
            foreach (var comment in part.WorksheetCommentsPart?.Comments?.GetFirstChild<CommentList>()?.Elements<Comment>() ?? [])
            {
                if (string.IsNullOrEmpty(comment.Reference?.Value))
                {
                    continue;
                }

                var pos = CellRef.Parse(comment.Reference.Value!);
                hi = Math.Max(hi, rows ? pos.Row : pos.Column);
            }

            if (DrawingAnchorBounds(part, rows) is { } anchors)
            {
                hi = Math.Max(hi, anchors.Hi);
            }

            if (hi > 0 && start <= hi)
            {
                throw OfficeMcpException.InvalidData(
                    $"сдвиг {AxisNoun(rows)} пересекает якоря рисунков/примечаний; выполните операцию в Live-режиме");
            }
        }

        return PlanSortEdits(EnumerateSortStates(part), rows, insert, start, end, count, growingTable, removedFilter);
    }

    private static IEnumerable<SortState> EnumerateSortStates(WorksheetPart part)
    {
        IEnumerable<OpenXmlElement> owners = TablesOnSheet(part).Prepend<OpenXmlElement>(part.Worksheet!);
        return owners.SelectMany(OwnerSortStates);
    }

    private static IEnumerable<SortState> OwnerSortStates(OpenXmlElement owner)
    {
        if (owner.GetFirstChild<SortState>() is { } direct) yield return direct;
        if (owner.GetFirstChild<AutoFilter>()?.GetFirstChild<SortState>() is { } nested) yield return nested;
    }

    private static RangeRef SortRange(string? reference)
    {
        try
        {
            return RangeRef.Parse(reference ?? "");
        }
        catch (OfficeMcpException)
        {
            throw OfficeMcpException.InvalidData(
                $"не удалось определить диапазон сортировки '{reference}'; выполните операцию в Live-режиме");
        }
    }

    // Capture original coordinates before any cells move. Apply once, before saving table parts.
    private static List<Action> PlanSortEdits(IEnumerable<SortState> sorts, bool rows, bool insert, int start, int end,
        int count, Table? growingTable, AutoFilter? removedFilter)
    {
        var edits = new List<Action>();
        foreach (var sort in sorts)
        {
            if (removedFilter is not null && sort.Parent == removedFilter) continue;
            var grow = growingTable is not null && sort.Ancestors<Table>().Contains(growingTable);
            var horizontal = sort.ColumnSort?.Value == true;

            string? Translate(RangeRef range, bool key)
            {
                var first = AxisStart(range, rows);
                var last = AxisEnd(range, rows);
                var (lo, hi) = ShiftSpan(first, last, insert, start, end, count);
                // Extend a table sort ending on the last data row, excluding any totals.
                // A left-to-right sort identifies a particular row as its key.
                if (grow && last == start - 1 && !(key && horizontal)) hi += count;
                if (hi < lo) return null;
                return (rows
                    ? new RangeRef(new CellRef(lo, range.Start.Column), new CellRef(hi, range.End.Column))
                    : new RangeRef(new CellRef(range.Start.Row, lo), new CellRef(range.End.Row, hi))).Address;
            }

            var target = Translate(SortRange(sort.Reference?.Value), key: false);
            if (target is null)
            {
                edits.Add(sort.Remove);
                continue;
            }

            edits.Add(() => sort.Reference = target);
            foreach (var condition in sort.Elements<SortCondition>())
            {
                var range = SortRange(condition.Reference?.Value);
                var key = Translate(range, key: true);
                if (key is null || (!insert && rows == horizontal &&
                    AxisStart(range, rows) <= end && AxisEnd(range, rows) >= start))
                {
                    throw OfficeMcpException.InvalidData(
                        $"удаление затрагивает ключ сортировки {range.Address}; выполните операцию в Live-режиме");
                }

                edits.Add(() => condition.Reference = key);
            }
        }

        return edits;
    }

    /// <summary>R20-07: insertion must not push any movable object past the sheet limit. Computes the new
    /// end of every shifted/expanding object in long — values, formatting-only rows/cells, column
    /// definitions, merges, tables (including the growing one), filters, hyperlinks, notes, formula-group
    /// refs and validation/CF regions. ComputeUsedRange alone misses formatting-only objects.</summary>
    private static void CheckSheetLimits(WorksheetPart part, bool rows, int start, int count)
    {
        var worksheet = part.Worksheet!;
        var limit = rows ? CellRef.MaxRow : CellRef.MaxColumn;
        long worst = 0;

        void Consider(int oe)
        {
            worst = Math.Max(worst, oe >= start ? (long)oe + count : oe);
        }

        void ConsiderRef(string? reference)
        {
            if (string.IsNullOrEmpty(reference))
            {
                return;
            }

            Consider(AxisEnd(RangeRef.Parse(reference), rows));
        }

        void ConsiderRegions(string? sqref)
        {
            foreach (var region in (sqref ?? "").Split(' ', StringSplitOptions.RemoveEmptyEntries))
            {
                ConsiderRef(region);
            }
        }

        var sheetData = worksheet.GetFirstChild<SheetData>();
        if (sheetData is not null)
        {
            foreach (var row in sheetData.Elements<Row>())
            {
                if (rows && row.RowIndex is { } ri)
                {
                    Consider((int)ri.Value);
                }

                foreach (var cell in row.Elements<Cell>())
                {
                    if (cell.CellReference?.Value is { } cr && CellRef.TryParse(cr, out var pos))
                    {
                        Consider(rows ? pos.Row : pos.Column);
                    }

                    ConsiderRef(cell.CellFormula?.Reference?.Value);
                }
            }
        }

        if (!rows)
        {
            foreach (var column in worksheet.GetFirstChild<Columns>()?.Elements<Column>() ?? [])
            {
                Consider((int)(column.Max?.Value ?? column.Min?.Value ?? 0));
            }
        }

        foreach (var merge in worksheet.GetFirstChild<MergeCells>()?.Elements<MergeCell>() ?? [])
        {
            ConsiderRef(merge.Reference?.Value);
        }

        foreach (var table in TablesOnSheet(part))
        {
            ConsiderRef(table.Reference?.Value);
            ConsiderRef(table.GetFirstChild<AutoFilter>()?.Reference?.Value);
        }

        ConsiderRef(worksheet.GetFirstChild<AutoFilter>()?.Reference?.Value);
        foreach (var sort in EnumerateSortStates(part))
        {
            Consider(AxisEnd(SortRange(sort.Reference?.Value), rows));
            foreach (var condition in sort.Elements<SortCondition>())
            {
                Consider(AxisEnd(SortRange(condition.Reference?.Value), rows));
            }
        }

        foreach (var hyperlink in worksheet.GetFirstChild<Hyperlinks>()?.Elements<Hyperlink>() ?? [])
        {
            ConsiderRef(hyperlink.Reference?.Value);
        }

        foreach (var comment in part.WorksheetCommentsPart?.Comments?.GetFirstChild<CommentList>()?.Elements<Comment>() ?? [])
        {
            ConsiderRef(comment.Reference?.Value);
        }

        foreach (var validation in DataValidationRules(worksheet))
        {
            ConsiderRegions(validation.SequenceOfReferences?.InnerText);
        }

        foreach (var cf in worksheet.Elements<ConditionalFormatting>())
        {
            ConsiderRegions(cf.SequenceOfReferences?.InnerText);
        }

        if (worst > limit)
        {
            throw OfficeMcpException.InvalidData("вставка выходит за пределы листа Excel");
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
    private static void ApplyBandEdit(WorksheetPart part, List<Action> sortEdits, bool rows, bool insert, int start, int count, Table? growingTable = null)
    {
        var end = start + count - 1;
        var worksheet = part.Worksheet!;

        foreach (var edit in sortEdits) edit();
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
        ShiftRangeList(DataValidationRules(worksheet).ToList(), rows, insert, start, end, count,
            v => v.SequenceOfReferences?.InnerText, (v, s) => v.SequenceOfReferences = new ListValue<StringValue> { InnerText = s });
        if (worksheet.GetFirstChild<DataValidations>() is { } validations)
        {
            // ShiftRangeList dropped rules whose every region was deleted; keep the container honest.
            var remaining = validations.Elements<DataValidation>().Count();
            if (remaining > 0)
            {
                validations.Count = (uint)remaining;
            }
            else
            {
                validations.Remove();
            }
        }

        ShiftRangeList(worksheet.Elements<ConditionalFormatting>().ToList(), rows, insert, start, end, count,
            c => c.SequenceOfReferences?.InnerText, (c, s) => c.SequenceOfReferences = new ListValue<StringValue> { InnerText = s });
        ShiftSheetAutoFilter(part, rows, insert, start, end, count);
    }

    /// <summary>R20-05: SetDataValidation stores rules inside the DataValidations container, so both
    /// the guard and the shifter must read them from there — direct worksheet children are always empty.</summary>
    private static IEnumerable<DataValidation> DataValidationRules(Worksheet worksheet) =>
        worksheet.GetFirstChild<DataValidations>()?.Elements<DataValidation>() ?? [];

    /// <summary>R20-04: the full band of addresses a shift moves or deletes, computed before mutation so
    /// FinishChanges clears every dependent cache — including direct references to cells that vanish.
    /// Spans every column (row edit) or every row (column edit); null when nothing at/after start exists.</summary>
    private static RangeRef? AffectedBand(WorksheetPart part, bool rows, int start, int count, bool insert)
    {
        var sheetData = part.Worksheet!.GetFirstChild<SheetData>();
        if (sheetData is null)
        {
            return null;
        }

        var used = ComputeUsedRange(sheetData);
        if (used is not { } u)
        {
            return null;
        }

        var oldEnd = rows ? u.End.Row : u.End.Column;
        if (oldEnd < start)
        {
            return null;
        }

        var newEnd = insert ? oldEnd + count : oldEnd;
        return rows
            ? new RangeRef(new CellRef(start, 1), new CellRef(newEnd, CellRef.MaxColumn))
            : new RangeRef(new CellRef(1, start), new CellRef(CellRef.MaxRow, newEnd));
    }

    /// <summary>Merge-style arithmetic on one axis: insertion inside expands, deletion inside shrinks.</summary>
    private static (int NewStart, int NewEnd) ShiftSpan(int s, int e, bool insert, int start, int end, int count)
    {
        if (insert)
        {
            return (s >= start ? s + count : s, e >= start ? e + count : e);
        }

        return (s < start ? s : s > end ? s - count : start, e < start ? e : e > end ? e - count : start - 1);
    }

    /// <summary>R20-05: shifts the sheet autofilter, its relative FilterColumn ids and the local _xlnm._FilterDatabase name. A filter left without data rows (or without
    /// columns) is removed together with its sort state and service name.</summary>
    private static void ShiftSheetAutoFilter(WorksheetPart part, bool rows, bool insert, int start, int end, int count)
    {
        var worksheet = part.Worksheet!;
        if (worksheet.GetFirstChild<AutoFilter>() is not { } filter || filter.Reference?.Value is not { } reference)
        {
            return;
        }

        var bounds = RangeRef.Parse(reference);
        var (newStart, newEnd) = ShiftSpan(AxisStart(bounds, rows), AxisEnd(bounds, rows), insert, start, end, count);
        if (rows ? newEnd <= newStart : newEnd < newStart)
        {
            filter.Remove();
            SetFilterDatabaseName(part, null);
            return;
        }

        var shifted = rows
            ? new RangeRef(new CellRef(newStart, bounds.Start.Column), new CellRef(newEnd, bounds.End.Column))
            : new RangeRef(new CellRef(bounds.Start.Row, newStart), new CellRef(bounds.End.Row, newEnd));
        filter.Reference = shifted.Address;

        if (!rows)
        {
            // ColumnId is relative to the filter start: go through absolute column coordinates.
            foreach (var column in filter.Elements<FilterColumn>())
            {
                if (column.ColumnId is null)
                {
                    continue;
                }

                var absolute = bounds.Start.Column + (int)column.ColumnId.Value;
                var moved = insert ? (absolute >= start ? absolute + count : absolute)
                    : absolute > end ? absolute - count : absolute;
                column.ColumnId = (uint)(moved - newStart);
            }
        }

        SetFilterDatabaseName(part, shifted);
    }

    /// <summary>Updates or removes the local _xlnm._FilterDatabase name bound to this sheet.</summary>
    private static void SetFilterDatabaseName(WorksheetPart part, RangeRef? bounds)
    {
        var doc = (SpreadsheetDocument)part.OpenXmlPackage;
        var workbook = doc.WorkbookPart!.Workbook!;
        var partId = doc.WorkbookPart!.GetIdOfPart(part);
        var sheetIndex = workbook.Sheets!.Elements<Sheet>().ToList().FindIndex(s => s.Id?.Value == partId);
        if (sheetIndex < 0 || workbook.GetFirstChild<DefinedNames>() is not { } names)
        {
            return;
        }

        var name = names.Elements<DefinedName>().FirstOrDefault(n =>
            n.Name?.Value == "_xlnm._FilterDatabase" && n.LocalSheetId?.Value == (uint)sheetIndex);
        if (name is null)
        {
            return;
        }

        if (bounds is not { } range)
        {
            name.Remove();
            if (!names.HasChildren)
            {
                names.Remove();
            }

            return;
        }

        var label = SheetNameOf(doc, part);
        var quoted = QuoteSheetName(label);
        var address = name.Text?.Contains('$') == true
            ? $"${CellRef.ColumnName(range.Start.Column)}${range.Start.Row}:${CellRef.ColumnName(range.End.Column)}${range.End.Row}"
            : range.Address;
        name.Text = $"{quoted}!{address}";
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
        ArrayIndex.Build(wsPart).EnsureVacant(target);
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
