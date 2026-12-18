using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;
using OfficeDotNetMCP.Infrastructure.Excel;

namespace OfficeDotNetMCP.Tools;

/// <summary>
/// File-mode tools: work with .xlsx on disk via Open XML, no installed Excel required.
/// If the file is locked by an open Excel workbook, errors direct the agent to excel_live_*.
/// </summary>
[McpServerToolType]
public sealed partial class ExcelFileTools(OpenXmlWorkbookService workbooks)
{
    [McpServerTool(Name = "excel_file_create_workbook", Idempotent = false)]
    [Description("Create a new .xlsx workbook on disk without Excel. Fails if the file already exists. " +
                 "Each sheet may include seed data: rows of cells (number, string, boolean or null); " +
                 "strings starting with '=' become formulas (recalculated when opened in Excel).")]
    public object CreateWorkbook(
        [Description("Path of the .xlsx file to create")] string path,
        [Description("Sheets to create; defaults to a single empty 'Sheet1'")] SheetSeed[]? sheets = null)
    {
        var result = workbooks.CreateWorkbookWithSheets(path, sheets);
        return new { path = result.Path, sheets = result.Sheets };
    }

    [McpServerTool(Name = "excel_file_list_sheets", ReadOnly = true, Idempotent = true)]
    [Description("List worksheet names of an .xlsx file on disk (no Excel required).")]
    public string[] ListSheets(
        [Description("Path of the .xlsx file")] string path) =>
        workbooks.ListSheets(path);

    [McpServerTool(Name = "excel_file_add_sheet", Idempotent = false)]
    [Description("Add a new worksheet to an .xlsx file on disk. Fails if the file is locked by Excel (use excel_live_* instead). " +
                 "Cached results of structure-dependent formulas (SHEET/SHEETS, 3D ranges whose sheet sequence changed) " +
                 "are cleared; the workbook is marked for full recalculation when opened in Excel.")]
    public object AddSheet(
        [Description("Path of the .xlsx file")] string path,
        [Description("New sheet name (1-31 chars, no []:*?/\\)")] string name,
        [Description("1-based position among sheets; appends to the end when omitted")] int? position = null)
    {
        var result = workbooks.AddSheetWithSheets(path, name, position);
        return new { path, sheets = result.Sheets };
    }

    [McpServerTool(Name = "excel_file_read_range", ReadOnly = true, Idempotent = true)]
    [Description("Read cell values and formulas from an .xlsx file on disk (no Excel required). " +
                 "Returns rows of {value, formula}. Formula cells return the cached value (may be null " +
                 "until the file is opened in Excel). Range uses A1 notation ('A1', 'B2:D10'); omit to read the used range. " +
                 "Up to 250000 cells as whole rows. Range is the page, requestedRange the input bounds. " +
                 "If truncated, pass nextRange as range. No snapshot across calls.")]
    public RangeData ReadRange(
        [Description("Path of the .xlsx file")] string path,
        [Description("Worksheet name")] string sheet,
        [Description("A1 range; omit for the whole used range")] string? range = null) =>
        workbooks.ReadRange(path, sheet, range);

    [McpServerTool(Name = "excel_file_write_range", Destructive = true, Idempotent = false)]
    [Description("Write values into an .xlsx file on disk starting at an A1 cell (no Excel required). " +
                 "Values: rectangular rows of number/string/boolean/null; strings starting with '=' become formulas. " +
                 "Overwrites existing cells. Fails if the file is locked by Excel (use excel_live_* instead).")]
    public object WriteRange(
        [Description("Path of the .xlsx file")] string path,
        [Description("Worksheet name")] string sheet,
        [Description("Top-left A1 cell to write at, e.g. 'B2'")] string startCell,
        [Description("Rectangular array of rows of cell values")] JsonElement[][] values)
    {
        var written = workbooks.WriteRange(path, sheet, startCell, values);
        return new { path, sheet, writtenRange = written };
    }

    [McpServerTool(Name = "excel_file_get_used_range", ReadOnly = true, Idempotent = true)]
    [Description("Get the used range (A1 address) of a worksheet in an .xlsx file on disk; null when the sheet is empty.")]
    public object GetUsedRange(
        [Description("Path of the .xlsx file")] string path,
        [Description("Worksheet name")] string sheet) =>
        new { path, sheet, usedRange = workbooks.GetUsedRange(path, sheet) };

    [McpServerTool(Name = "excel_file_get_formulas", ReadOnly = true, Idempotent = true)]
    [Description("Page through formula cells with cached values (no calculation) in sheet, row, column order. " +
                 "When truncated, pass nextIndex as startIndex. No snapshot across calls.")]
    public ExcelPage<FormulaCell> GetFormulas(
        [Description("Path of the .xlsx file")] string path,
        [Description("Worksheet name; omit for all sheets")] string? sheet = null,
        [Description("Zero-based match index")] long startIndex = 0,
        [Description("Page size, 1 to 2000")] int maxResults = 2000) =>
        workbooks.GetFormulas(path, sheet, startIndex, maxResults);

    [McpServerTool(Name = "excel_file_list_names", ReadOnly = true, Idempotent = true)]
    [Description("List defined names of an .xlsx file on disk: name, reference ('=...') and scope (null = workbook, otherwise sheet name).")]
    public NamedRange[] ListNames(
        [Description("Path of the .xlsx file")] string path) =>
        workbooks.ListNames(path);

    [McpServerTool(Name = "excel_file_define_name", Idempotent = true)]
    [Description("Define (or overwrite) a named range in an .xlsx file on disk, e.g. name='Sales', refersTo='Sheet1!$A$1:$A$10'. " +
                 "Names make formulas readable: '=SUM(Sales)'. Fails if the file is locked by Excel (use excel_live_* instead).")]
    public NamedRange DefineName(
        [Description("Path of the .xlsx file")] string path,
        [Description("Name to define (letters/digits/._\\, not cell-like)")] string name,
        [Description("Reference, e.g. 'Sheet1!$A$1:$A$10' or '=Sheet1!$A$1'")] string refersTo,
        [Description("Scope the name to this sheet; omit for workbook scope")] string? sheet = null) =>
        workbooks.DefineName(path, name, refersTo, sheet);

    [McpServerTool(Name = "excel_file_delete_name", Destructive = true, Idempotent = true)]
    [Description("Delete a defined name from an .xlsx file on disk. Formulas using it will show #NAME? when opened in Excel.")]
    public object DeleteName(
        [Description("Path of the .xlsx file")] string path,
        [Description("Name to delete")] string name,
        [Description("Sheet scope of the name; omit for workbook scope")] string? sheet = null)
    {
        workbooks.DeleteName(path, name, sheet);
        return new { path, name, deleted = true };
    }
}
