using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Excel;

/// <summary>CODE_REVIEW_17 R17-04: a workbook tab can be a worksheet (WorksheetPart) or a
/// chartsheet/dialogsheet (other part types). Cell/table/formula indexes must include only
/// WorksheetPart parts; the full tab order (every Sheet element) is kept separately for File
/// positions, localSheetId and structure functions.</summary>
public sealed partial class OpenXmlWorkbookService
{
    /// <summary>Worksheet tabs in full tab order, paired with their WorksheetPart. Non-worksheet
    /// parts (chartsheets, dialogsheets) are skipped so a chartsheet never reaches a grid cast.</summary>
    private static IEnumerable<(Sheet Sheet, WorksheetPart Part)> GridSheets(WorkbookPart book)
    {
        foreach (var sheet in book.Workbook!.Descendants<Sheet>())
        {
            if (ResolveSheetPart(book, sheet) is WorksheetPart part)
            {
                yield return (sheet, part);
            }
        }
    }

    private static OpenXmlPart ResolveSheetPart(WorkbookPart book, Sheet sheet)
    {
        var id = sheet.Id?.Value;
        if (string.IsNullOrEmpty(id) || !book.TryGetPartById(id, out var part))
        {
            throw OfficeMcpException.InvalidData(
                $"workbook.xml: для листа '{sheet.Name}' не найдена связь r:id='{id}'; восстановите книгу в Excel");
        }

        return part;
    }

    private static void ValidateCellAddresses(WorksheetPart part)
    {
        if (part.Worksheet!.GetFirstChild<SheetData>() is not { } data) return;

        // Check the usual row-major order in constant space. Unordered sheets need
        // an index only when an address moves backwards, to distinguish duplicates.
        var previous = default(CellRef);
        HashSet<CellRef>? seen = null;
        var cells = data.Elements<Row>().SelectMany(row => row.Elements<Cell>());
        foreach (var cell in cells)
        {
            var address = cell.CellReference?.Value;
            if (string.IsNullOrEmpty(address) || !CellRef.TryParse(address, out var current))
            {
                throw OfficeMcpException.InvalidData(
                    $"{part.Uri}: адрес c@r='{address}' не поддерживается (строка {(cell.Parent as Row)?.RowIndex}); используйте Live-режим");
            }

            if (seen is null && (current.Row < previous.Row ||
                (current.Row == previous.Row && current.Column <= previous.Column)))
            {
                seen = cells.TakeWhile(other => other != cell)
                    .Select(other => CellRef.Parse(other.CellReference!.Value!)).ToHashSet();
            }
            if (seen is not null && !seen.Add(current))
            {
                throw OfficeMcpException.InvalidData(
                    $"{part.Uri}: повторяется адрес {current.Address}; восстановите книгу в Excel");
            }
            previous = current;
        }
    }
}
