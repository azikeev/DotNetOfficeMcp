using System.ComponentModel;
using ModelContextProtocol.Server;
using OfficeDotNetMCP.Infrastructure.Excel;

namespace OfficeDotNetMCP.Tools;

/// <summary>File-mode structure tools (stage 3.2): sheets, rows/columns, merges, sizes, visibility.</summary>
public sealed partial class ExcelFileTools
{
    [McpServerTool(Name = "excel_file_delete_sheet", Destructive = true, Idempotent = true)]
    [Description("Delete a worksheet from an .xlsx file on disk. Fails when it is the last sheet. " +
                 "Formulas referencing the deleted sheet will show #REF! when opened in Excel.")]
    public string[] DeleteSheet(
        [Description("Path of the .xlsx file")] string path,
        [Description("Worksheet to delete")] string sheet) =>
        workbooks.DeleteSheet(path, sheet);

    [McpServerTool(Name = "excel_file_rename_sheet", Idempotent = true)]
    [Description("Rename a worksheet in an .xlsx file on disk. References to the old name in formulas " +
                 "and defined names are rewritten automatically.")]
    public object RenameSheet(
        [Description("Path of the .xlsx file")] string path,
        [Description("Current worksheet name")] string sheet,
        [Description("New name (1-31 chars, no []:*?/\\)")] string newName)
    {
        var result = workbooks.RenameSheetWithSheets(path, sheet, newName);
        return new { path, sheet = newName, sheets = result.Sheets };
    }

    [McpServerTool(Name = "excel_file_move_sheet", Idempotent = true)]
    [Description("Move a worksheet to a new 1-based position in an .xlsx file on disk. Moving to the current position is a no-op. " +
                 "Cached results of structure-dependent formulas (SHEET/SHEETS, 3D ranges whose sheet sequence changed) " +
                 "are cleared; the workbook is marked for full recalculation when opened in Excel.")]
    public string[] MoveSheet(
        [Description("Path of the .xlsx file")] string path,
        [Description("Worksheet to move")] string sheet,
        [Description("Target 1-based position among sheets")] int position) =>
        workbooks.MoveSheet(path, sheet, position);

    [McpServerTool(Name = "excel_file_copy_sheet", Idempotent = false)]
    [Description("Copy a worksheet within an .xlsx file on disk under a new name. Copies values, formulas, " +
                 "formats and merges; drawings/hyperlinks/tables and sheet-scoped names are NOT copied. " +
                 "Cached results of structure-dependent formulas (SHEET/SHEETS, 3D ranges whose sheet sequence changed) " +
                 "are cleared in the source and the copy; the workbook is marked for full recalculation when opened in Excel.")]
    public string[] CopySheet(
        [Description("Path of the .xlsx file")] string path,
        [Description("Worksheet to copy")] string sheet,
        [Description("Name of the copy (1-31 chars, must be unique)")] string newName,
        [Description("1-based position for the copy; appends to the end when omitted")] int? position = null) =>
        workbooks.CopySheet(path, sheet, newName, position);

    [McpServerTool(Name = "excel_file_insert_rows", Destructive = true, Idempotent = false)]
    [Description("Insert empty rows into a worksheet of an .xlsx file on disk, shifting existing rows down. " +
                 "LIMITATION: formula references and defined names are NOT adjusted in file mode - " +
                 "use excel_live_insert_rows when reference adjustment matters.")]
    public object InsertRows(
        [Description("Path of the .xlsx file")] string path,
        [Description("Worksheet name")] string sheet,
        [Description("1-based row index to insert at (existing row shifts down)")] int startRow,
        [Description("Number of rows to insert (default 1)")] int count = 1) =>
        new { path, sheet, insertedRows = workbooks.InsertRows(path, sheet, startRow, count) };

    [McpServerTool(Name = "excel_file_delete_rows", Destructive = true, Idempotent = false)]
    [Description("Delete rows from a worksheet of an .xlsx file on disk, shifting rows below up. " +
                 "LIMITATION: formula references and defined names are NOT adjusted in file mode - " +
                 "use excel_live_delete_rows when reference adjustment matters.")]
    public object DeleteRows(
        [Description("Path of the .xlsx file")] string path,
        [Description("Worksheet name")] string sheet,
        [Description("1-based first row to delete")] int startRow,
        [Description("Number of rows to delete (default 1)")] int count = 1) =>
        new { path, sheet, deletedRows = workbooks.DeleteRows(path, sheet, startRow, count) };

    [McpServerTool(Name = "excel_file_insert_columns", Destructive = true, Idempotent = false)]
    [Description("Insert empty columns into a worksheet of an .xlsx file on disk, shifting existing columns right. " +
                 "LIMITATION: formula references and defined names are NOT adjusted in file mode - " +
                 "use excel_live_insert_columns when reference adjustment matters.")]
    public object InsertColumns(
        [Description("Path of the .xlsx file")] string path,
        [Description("Worksheet name")] string sheet,
        [Description("Column letter to insert at, e.g. 'B' (existing column shifts right)")] string startColumn,
        [Description("Number of columns to insert (default 1)")] int count = 1) =>
        new { path, sheet, insertedColumns = workbooks.InsertColumns(path, sheet, startColumn, count) };

    [McpServerTool(Name = "excel_file_delete_columns", Destructive = true, Idempotent = false)]
    [Description("Delete columns from a worksheet of an .xlsx file on disk, shifting columns to the right leftward. " +
                 "LIMITATION: formula references and defined names are NOT adjusted in file mode - " +
                 "use excel_live_delete_columns when reference adjustment matters.")]
    public object DeleteColumns(
        [Description("Path of the .xlsx file")] string path,
        [Description("Worksheet name")] string sheet,
        [Description("First column letter to delete, e.g. 'B'")] string startColumn,
        [Description("Number of columns to delete (default 1)")] int count = 1) =>
        new { path, sheet, deletedColumns = workbooks.DeleteColumns(path, sheet, startColumn, count) };

    [McpServerTool(Name = "excel_file_merge_cells", Destructive = true, Idempotent = false)]
    [Description("Merge a rectangular A1 range into one cell in an .xlsx file on disk. " +
                 "Only the top-left value is kept (like Excel). Fails on overlap with an existing merge.")]
    public object MergeCells(
        [Description("Path of the .xlsx file")] string path,
        [Description("Worksheet name")] string sheet,
        [Description("A1 range to merge, e.g. 'A1:C1'")] string range) =>
        new { path, sheet, mergedRange = workbooks.MergeCells(path, sheet, range) };

    [McpServerTool(Name = "excel_file_unmerge_cells", Destructive = true, Idempotent = true)]
    [Description("Unmerge all merged cells intersecting an A1 range in an .xlsx file on disk. Returns the removed merge ranges.")]
    public string[] UnmergeCells(
        [Description("Path of the .xlsx file")] string path,
        [Description("Worksheet name")] string sheet,
        [Description("A1 range to unmerge, e.g. 'A1:C1'")] string range) =>
        workbooks.UnmergeCells(path, sheet, range);

    [McpServerTool(Name = "excel_file_set_rows", Idempotent = true)]
    [Description("Set row height (points, 0 < height <= 409) and/or hidden state for a band of rows in an .xlsx file on disk.")]
    public object SetRows(
        [Description("Path of the .xlsx file")] string path,
        [Description("Worksheet name")] string sheet,
        [Description("1-based first row")] int startRow,
        [Description("Number of rows (default 1)")] int count = 1,
        [Description("Row height in points (0 < height <= 409); omit to leave unchanged")] double? height = null,
        [Description("Hide (true) or show (false) the rows; omit to leave unchanged")] bool? hidden = null) =>
        new { path, sheet, rows = workbooks.SetRows(path, sheet, startRow, count, height, hidden) };

    [McpServerTool(Name = "excel_file_set_columns", Idempotent = true)]
    [Description("Set column width (character units, 0-255) and/or hidden state for a band of columns in an .xlsx file on disk.")]
    public object SetColumns(
        [Description("Path of the .xlsx file")] string path,
        [Description("Worksheet name")] string sheet,
        [Description("First column letter, e.g. 'B'")] string startColumn,
        [Description("Number of columns (default 1)")] int count = 1,
        [Description("Column width in character units (0-255); omit to leave unchanged")] double? width = null,
        [Description("Hide (true) or show (false) the columns; omit to leave unchanged")] bool? hidden = null) =>
        new { path, sheet, columns = workbooks.SetColumns(path, sheet, startColumn, count, width, hidden) };

    [McpServerTool(Name = "excel_file_set_sheet_visibility", Idempotent = true)]
    [Description("Hide or show a worksheet in an .xlsx file on disk. The last visible sheet cannot be hidden.")]
    public SheetVisibilityResult SetSheetVisibility(
        [Description("Path of the .xlsx file")] string path,
        [Description("Worksheet name")] string sheet,
        [Description("true = visible, false = hidden")] bool visible) =>
        workbooks.SetSheetVisibility(path, sheet, visible);
}
