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

    private static void EnsureArrayEditAllowed(WorksheetPart part, RangeRef target)
    {
        foreach (var array in ArrayRanges(part))
        {
            if (!Overlaps(array, target))
            {
                continue;
            }

            var fullyCovered = target.Start.Row <= array.Start.Row && target.Start.Column <= array.Start.Column
                && target.End.Row >= array.End.Row && target.End.Column >= array.End.Column;
            if (!fullyCovered)
            {
                throw OfficeMcpException.InvalidData(
                    $"диапазон {target.Address} частично перезаписывает массив {array.Address}; " +
                    "измените массив целиком или используйте live-режим");
            }
        }
    }
}
