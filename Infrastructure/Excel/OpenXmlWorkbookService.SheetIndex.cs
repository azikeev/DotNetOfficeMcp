using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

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
            if (sheet.Id?.Value is { } id && book.GetPartById(id) is WorksheetPart part)
            {
                yield return (sheet, part);
            }
        }
    }
}
