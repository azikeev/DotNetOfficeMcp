using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Excel;

/// <summary>CODE_REVIEW_17 R17-03: legacy CSE arrays (CellFormula FormulaType=Array with a
/// single-cell or multi-cell Reference). File mode cannot spill, so a partial overwrite of an array is rejected
/// and a values copy of an array cell with a cleared (stale) cache is refused.</summary>
public sealed partial class OpenXmlWorkbookService
{
    private static void EnsureArrayEditAllowed(WorksheetPart part, RangeRef target) =>
        ArrayIndex.Build(part).EnsureWritable(target);

    /// <summary>R20-08: one pass over the sheet collecting CSE, spill and What-If output ranges, so a bulk replace
    /// checks many matches without re-walking the XML per match.</summary>
    private sealed class ArrayIndex
    {
        internal sealed record Group(RangeRef Range, CellRef Master, bool MasterHasCache, bool IsDataTable);

        private readonly List<Group> _groups;
        // A 1x1 CSE can be replaced directly. A What-If table also depends on input references.
        private List<Group>? _writeGuards;

        private ArrayIndex(List<Group> groups) => _groups = groups;

        public static ArrayIndex Build(WorksheetPart part)
        {
            var groups = new List<Group>();
            foreach (var cell in part.Worksheet!.Descendants<Cell>())
            {
                if (cell.CellFormula is { } f
                    && (f.FormulaType?.Value == CellFormulaValues.Array || f.FormulaType?.Value == CellFormulaValues.DataTable)
                    && f.Reference?.Value is { } reference
                    && cell.CellReference?.Value is { } cr)
                {
                    var range = RangeRef.Parse(reference);
                    groups.Add(new Group(range, CellRef.Parse(cr), cell.CellValue is not null,
                        f.FormulaType!.Value == CellFormulaValues.DataTable));
                }
            }

            return new ArrayIndex(groups);
        }

        public void EnsureVacant(RangeRef target)
        {
            if (_groups.FirstOrDefault(g => Overlaps(g.Range, target)) is { } group)
            {
                throw OfficeMcpException.InvalidData(
                    $"диапазон {target.Address} занят массивом {group.Range.Address}; освободите его или используйте Live-режим");
            }
        }

        public void EnsureWritable(RangeRef target)
        {
            foreach (var g in _writeGuards ??= _groups.Where(g => g.IsDataTable || g.Range.Start != g.Range.End).ToList())
            {
                if (!Overlaps(g.Range, target)) continue;
                if (g.IsDataTable)
                {
                    throw OfficeMcpException.InvalidData(
                        $"диапазон {target.Address} затрагивает таблицу подстановки {g.Range.Address}; используйте Live-режим");
                }

                var fullyCovered = target.Start.Row <= g.Range.Start.Row && target.Start.Column <= g.Range.Start.Column
                    && target.End.Row >= g.Range.End.Row && target.End.Column >= g.Range.End.Column;
                if (!fullyCovered)
                {
                    throw OfficeMcpException.InvalidData(
                        $"диапазон {target.Address} частично перезаписывает массив {g.Range.Address}; " +
                        "измените массив целиком или используйте Live-режим");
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
