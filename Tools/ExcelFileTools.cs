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
public sealed class ExcelFileTools(OpenXmlWorkbookService workbooks)
{
    [McpServerTool(Name = "excel_file_create_workbook", Idempotent = false)]
    [Description("Create a new .xlsx workbook on disk without Excel. Fails if the file already exists. " +
                 "Each sheet may include seed data: rows of cells (number, string, boolean or null); " +
                 "strings starting with '=' become formulas (recalculated when opened in Excel).")]
    public object CreateWorkbook(
        [Description("Path of the .xlsx file to create")] string path,
        [Description("Sheets to create; defaults to a single empty 'Sheet1'")] SheetSeed[]? sheets = null)
    {
        var full = workbooks.CreateWorkbook(path, sheets);
        return new { path = full, sheets = workbooks.ListSheets(full) };
    }

    [McpServerTool(Name = "excel_file_list_sheets", ReadOnly = true, Idempotent = true)]
    [Description("List worksheet names of an .xlsx file on disk (no Excel required).")]
    public string[] ListSheets(
        [Description("Path of the .xlsx file")] string path) =>
        workbooks.ListSheets(path);

    [McpServerTool(Name = "excel_file_add_sheet", Idempotent = false)]
    [Description("Add a new worksheet to an .xlsx file on disk. Fails if the file is locked by Excel (use excel_live_* instead).")]
    public object AddSheet(
        [Description("Path of the .xlsx file")] string path,
        [Description("New sheet name (1-31 chars, no []:*?/\\)")] string name,
        [Description("1-based position among sheets; appends to the end when omitted")] int? position = null)
    {
        workbooks.AddSheet(path, name, position);
        return new { path, sheets = workbooks.ListSheets(path) };
    }

    [McpServerTool(Name = "excel_file_read_range", ReadOnly = true, Idempotent = true)]
    [Description("Read cell values and formulas from an .xlsx file on disk (no Excel required). " +
                 "Returns rows of {value, formula}. Formula cells return the cached value (may be null " +
                 "until the file is opened in Excel). Range uses A1 notation ('A1', 'B2:D10'); omit to read the used range.")]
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
}
