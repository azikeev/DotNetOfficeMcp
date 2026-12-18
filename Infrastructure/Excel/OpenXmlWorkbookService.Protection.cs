using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Excel;

public sealed partial class OpenXmlWorkbookService
{
    private static void EnsureSheetEditable(WorksheetPart part)
    {
        if (part.Worksheet!.GetFirstChild<SheetProtection>()?.Sheet?.Value == true)
        {
            throw OfficeMcpException.InvalidData(
                $"лист {part.Uri} защищён; снимите защиту в Excel или используйте Live-режим");
        }
    }

    private static void EnsureWorkbookStructureEditable(Workbook book)
    {
        if (book.WorkbookProtection?.LockStructure?.Value == true)
        {
            throw OfficeMcpException.InvalidData(
                "структура книги защищена; снимите защиту в Excel или используйте Live-режим");
        }
    }
}
