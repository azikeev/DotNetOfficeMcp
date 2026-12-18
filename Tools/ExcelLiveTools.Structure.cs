using System.ComponentModel;
using ModelContextProtocol.Server;
using OfficeDotNetMCP.Infrastructure.Excel;

namespace OfficeDotNetMCP.Tools;

/// <summary>Live-mode structure tools (stage 3.2): sheets, rows/columns, merges, sizes, visibility, freeze panes.</summary>
public sealed partial class ExcelLiveTools
{
    [McpServerTool(Name = "excel_live_add_sheet", Idempotent = false)]
    [Description("Add a new empty worksheet to a workbook open in Excel. Optionally place it at a 1-based position.")]
    public Task<string[]> AddSheet(
        [Description("Open workbook name or full path")] string workbook,
        [Description("New sheet name (1-31 chars, no []:*?/\\, must be unique)")] string name,
        [Description("1-based position among sheets; appends to the end when omitted")] int? position = null,
        CancellationToken cancellationToken = default) =>
        live.AddSheetAsync(workbook, name, position, cancellationToken);

    [McpServerTool(Name = "excel_live_delete_sheet", Destructive = true, Idempotent = true)]
    [Description("Delete a worksheet from a workbook open in Excel (no confirmation dialog). " +
                 "Fails when it is the last sheet. Excel adjusts formulas referencing it to #REF!.")]
    public Task<string[]> DeleteSheet(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet to delete")] string sheet,
        CancellationToken cancellationToken = default) =>
        live.DeleteSheetAsync(workbook, sheet, cancellationToken);

    [McpServerTool(Name = "excel_live_rename_sheet", Idempotent = true)]
    [Description("Rename a worksheet in a workbook open in Excel. Excel updates all formula references automatically.")]
    public Task<string> RenameSheet(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Current worksheet name")] string sheet,
        [Description("New name (1-31 chars, no []:*?/\\)")] string newName,
        CancellationToken cancellationToken = default) =>
        live.RenameSheetAsync(workbook, sheet, newName, cancellationToken);

    [McpServerTool(Name = "excel_live_move_sheet", Idempotent = true)]
    [Description("Move a worksheet to a new 1-based position in a workbook open in Excel.")]
    public Task<string[]> MoveSheet(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet to move")] string sheet,
        [Description("Target 1-based position among sheets")] int position,
        CancellationToken cancellationToken = default) =>
        live.MoveSheetAsync(workbook, sheet, position, cancellationToken);

    [McpServerTool(Name = "excel_live_copy_sheet", Idempotent = false)]
    [Description("Copy a worksheet within a workbook open in Excel under a new name (full copy: values, " +
                 "formulas, formats, objects). Optionally place the copy at a 1-based position.")]
    public Task<string[]> CopySheet(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet to copy")] string sheet,
        [Description("Name of the copy (1-31 chars, must be unique)")] string newName,
        [Description("1-based position for the copy; appends to the end when omitted")] int? position = null,
        CancellationToken cancellationToken = default) =>
        live.CopySheetAsync(workbook, sheet, newName, position, cancellationToken);

    [McpServerTool(Name = "excel_live_insert_rows", Destructive = true, Idempotent = false)]
    [Description("Insert empty rows into a worksheet open in Excel, shifting existing rows down. " +
                 "Excel adjusts formula references, names and formats automatically.")]
    public Task<string> InsertRows(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet name")] string sheet,
        [Description("1-based row index to insert at (existing row shifts down)")] int startRow,
        [Description("Number of rows to insert (default 1)")] int count = 1,
        CancellationToken cancellationToken = default) =>
        live.InsertRowsAsync(workbook, sheet, startRow, count, cancellationToken);

    [McpServerTool(Name = "excel_live_delete_rows", Destructive = true, Idempotent = false)]
    [Description("Delete rows from a worksheet open in Excel, shifting rows below up. " +
                 "Excel adjusts formula references automatically.")]
    public Task<string> DeleteRows(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet name")] string sheet,
        [Description("1-based first row to delete")] int startRow,
        [Description("Number of rows to delete (default 1)")] int count = 1,
        CancellationToken cancellationToken = default) =>
        live.DeleteRowsAsync(workbook, sheet, startRow, count, cancellationToken);

    [McpServerTool(Name = "excel_live_insert_columns", Destructive = true, Idempotent = false)]
    [Description("Insert empty columns into a worksheet open in Excel, shifting existing columns right. " +
                 "Excel adjusts formula references, names and formats automatically.")]
    public Task<string> InsertColumns(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet name")] string sheet,
        [Description("Column letter to insert at, e.g. 'B' (existing column shifts right)")] string startColumn,
        [Description("Number of columns to insert (default 1)")] int count = 1,
        CancellationToken cancellationToken = default) =>
        live.InsertColumnsAsync(workbook, sheet, startColumn, count, cancellationToken);

    [McpServerTool(Name = "excel_live_delete_columns", Destructive = true, Idempotent = false)]
    [Description("Delete columns from a worksheet open in Excel, shifting columns to the right leftward. " +
                 "Excel adjusts formula references automatically.")]
    public Task<string> DeleteColumns(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet name")] string sheet,
        [Description("First column letter to delete, e.g. 'B'")] string startColumn,
        [Description("Number of columns to delete (default 1)")] int count = 1,
        CancellationToken cancellationToken = default) =>
        live.DeleteColumnsAsync(workbook, sheet, startColumn, count, cancellationToken);

    [McpServerTool(Name = "excel_live_merge_cells", Destructive = true, Idempotent = true)]
    [Description("Merge a rectangular A1 range into one cell in a workbook open in Excel (no warning dialog). " +
                 "Only the top-left value is kept.")]
    public Task<string> MergeCells(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet name")] string sheet,
        [Description("A1 range to merge, e.g. 'A1:C1'")] string range,
        CancellationToken cancellationToken = default) =>
        live.MergeCellsAsync(workbook, sheet, range, cancellationToken);

    [McpServerTool(Name = "excel_live_unmerge_cells", Destructive = true, Idempotent = true)]
    [Description("Unmerge all merged cells intersecting an A1 range in a workbook open in Excel. Returns the unmerged ranges.")]
    public Task<string[]> UnmergeCells(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet name")] string sheet,
        [Description("A1 range to unmerge, e.g. 'A1:C1'")] string range,
        CancellationToken cancellationToken = default) =>
        live.UnmergeCellsAsync(workbook, sheet, range, cancellationToken);

    [McpServerTool(Name = "excel_live_set_rows", Idempotent = true)]
    [Description("Set row height (points, 0 < height <= 409) and/or hidden state for a band of rows in a workbook open in Excel.")]
    public Task<string> SetRows(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet name")] string sheet,
        [Description("1-based first row")] int startRow,
        [Description("Number of rows (default 1)")] int count = 1,
        [Description("Row height in points (0 < height <= 409); omit to leave unchanged")] double? height = null,
        [Description("Hide (true) or show (false) the rows; omit to leave unchanged")] bool? hidden = null,
        CancellationToken cancellationToken = default) =>
        live.SetRowsAsync(workbook, sheet, startRow, count, height, hidden, cancellationToken);

    [McpServerTool(Name = "excel_live_set_columns", Idempotent = true)]
    [Description("Set column width (character units, 0-255) and/or hidden state for a band of columns in a workbook open in Excel.")]
    public Task<string> SetColumns(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet name")] string sheet,
        [Description("First column letter, e.g. 'B'")] string startColumn,
        [Description("Number of columns (default 1)")] int count = 1,
        [Description("Column width in character units (0-255); omit to leave unchanged")] double? width = null,
        [Description("Hide (true) or show (false) the columns; omit to leave unchanged")] bool? hidden = null,
        CancellationToken cancellationToken = default) =>
        live.SetColumnsAsync(workbook, sheet, startColumn, count, width, hidden, cancellationToken);

    [McpServerTool(Name = "excel_live_set_sheet_visibility", Idempotent = true)]
    [Description("Hide or show a worksheet in a workbook open in Excel. The last visible sheet cannot be hidden.")]
    public Task<SheetVisibilityResult> SetSheetVisibility(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet name")] string sheet,
        [Description("true = visible, false = hidden")] bool visible,
        CancellationToken cancellationToken = default) =>
        live.SetSheetVisibilityAsync(workbook, sheet, visible, cancellationToken);

    [McpServerTool(Name = "excel_live_freeze_panes", Idempotent = true)]
    [Description("Freeze rows above and columns left of an A1 cell in a workbook open in Excel " +
                 "(e.g. 'B2' freezes row 1 and column A; 'A2' freezes row 1 only). 'A1' unfreezes. " +
                 "Activates the sheet in the user's window.")]
    public Task<FreezePanesResult> FreezePanes(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet name")] string sheet,
        [Description("Top-left unfrozen A1 cell; 'A1' unfreezes panes")] string cell,
        CancellationToken cancellationToken = default) =>
        live.FreezePanesAsync(workbook, sheet, cell, cancellationToken);
}
