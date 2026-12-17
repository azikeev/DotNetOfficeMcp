using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Excel;

/// <summary>CODE_REVIEW_17 R17-03: legacy CSE arrays (CellFormula FormulaType=Array with a
/// multi-cell Reference). File mode cannot spill, so a partial overwrite of an array is rejected
/// and a values copy of an array cell with a cleared (stale) cache is refused.</summary>
public sealed partial class OpenXmlWorkbookService
{
    private static IReadOnlyList<RangeRef> ArrayRanges(WorksheetPart part)
    {
        var ranges = new List<RangeRef>();
        foreach (var cell in part.Worksheet!.Descendants<Cell>())
        {
            if (cell.CellFormula is { } f
                && f.FormulaType?.Value == CellFormulaValues.Array
                && f.Reference?.Value is { } reference)
            {
                var range = RangeRef.Parse(reference);
                if (range.RowCount > 1 || range.ColumnCount > 1)
                {
                    ranges.Add(range);
                }
            }
        }

        return ranges;
    }

    private static IReadOnlyList<(RangeRef Range, Cell Master)> ArrayMasters(WorksheetPart part)
    {
        var masters = new List<(RangeRef, Cell)>();
        foreach (var cell in part.Worksheet!.Descendants<Cell>())
        {
            if (cell.CellFormula is { } f
                && f.FormulaType?.Value == CellFormulaValues.Array
                && f.Reference?.Value is { } reference)
            {
                var range = RangeRef.Parse(reference);
                if (range.RowCount > 1 || range.ColumnCount > 1)
                {
                    masters.Add((range, cell));
                }
            }
        }

        return masters;
    }

    private static void EnsureArrayEditAllowed(WorksheetPart part, RangeRef target) =>
        ArrayIndex.Build(part).EnsureWritable(target);

    /// <summary>R20-08: one pass over the sheet collecting every multi-cell CSE group, so a bulk replace
    /// checks many matches without re-walking the XML per match.</summary>
    private sealed class ArrayIndex
    {
        internal sealed record Group(RangeRef Range, CellRef Master, string Formula, bool MasterHasCache);

        private readonly List<Group> _groups;

        private ArrayIndex(List<Group> groups) => _groups = groups;

        public static ArrayIndex Build(WorksheetPart part)
        {
            var groups = new List<Group>();
            foreach (var cell in part.Worksheet!.Descendants<Cell>())
            {
                if (cell.CellFormula is { } f
                    && f.FormulaType?.Value == CellFormulaValues.Array
                    && f.Reference?.Value is { } reference
                    && cell.CellReference?.Value is { } cr)
                {
                    var range = RangeRef.Parse(reference);
                    if (range.RowCount > 1 || range.ColumnCount > 1)
                    {
                        groups.Add(new Group(range, CellRef.Parse(cr), f.Text, cell.CellValue is not null));
                    }
                }
            }

            return new ArrayIndex(groups);
        }

        public void EnsureWritable(RangeRef target)
        {
            foreach (var g in _groups)
            {
                var fullyCovered = target.Start.Row <= g.Range.Start.Row && target.Start.Column <= g.Range.Start.Column
                    && target.End.Row >= g.Range.End.Row && target.End.Column >= g.Range.End.Column;
                if (Overlaps(g.Range, target) && !fullyCovered)
                {
                    throw OfficeMcpException.InvalidData(
                        $"диапазон {target.Address} частично перезаписывает массив {g.Range.Address}; " +
                        "измените массив целиком или используйте live-режим");
                }
            }
        }

        public IReadOnlyList<Group> Intersecting(RangeRef selection) =>
            _groups.Where(g => Overlaps(g.Range, selection)).ToList();
    }

    /// <summary>R20-11: addresses whose values-copy must refuse (stale master or missing output cache).
    /// Walks only the geometric intersection of each array with the selection, never the whole rectangle;
    /// the visit callback lets tests count walked addresses on a sparse million-row array.</summary>
    internal static HashSet<CellRef> StaleArraySources(WorksheetPart part, RangeRef selection, Action<CellRef>? visit = null)
    {
        var cells = part.Worksheet!.Descendants<Cell>()
            .Where(c => c.CellReference?.Value is not null)
            .ToDictionary(c => CellRef.Parse(c.CellReference!.Value!), c => c);
        var stale = new HashSet<CellRef>();
        foreach (var group in ArrayIndex.Build(part).Intersecting(selection))
        {
            var loRow = Math.Max(group.Range.Start.Row, selection.Start.Row);
            var hiRow = Math.Min(group.Range.End.Row, selection.End.Row);
            var loCol = Math.Max(group.Range.Start.Column, selection.Start.Column);
            var hiCol = Math.Min(group.Range.End.Column, selection.End.Column);
            for (var rr = loRow; rr <= hiRow; rr++)
            {
                for (var cc = loCol; cc <= hiCol; cc++)
                {
                    var addr = new CellRef(rr, cc);
                    visit?.Invoke(addr);
                    cells.TryGetValue(addr, out var output);
                    if (!group.MasterHasCache || output?.CellValue is null)
                    {
                        stale.Add(addr);
                    }
                }
            }
        }

        return stale;
    }
}
