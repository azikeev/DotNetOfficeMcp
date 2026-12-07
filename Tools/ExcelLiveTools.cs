using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;
using OfficeDotNetMCP.Infrastructure.Excel;

namespace OfficeDotNetMCP.Tools;

/// <summary>
/// Live-mode tools: work with workbooks open in the real Excel application via COM.
/// Writes are recalculated and shown to the user immediately. Requires installed Excel.
/// </summary>
[McpServerToolType]
public sealed class ExcelLiveTools(ExcelLiveService live)
{
    [McpServerTool(Name = "excel_live_list_workbooks", ReadOnly = true, Idempotent = true)]
    [Description("List workbooks currently open in Excel, with their sheets. Returns an empty list when Excel is not running.")]
    public Task<WorkbookInfo[]> ListWorkbooks(CancellationToken cancellationToken = default) =>
        live.ListWorkbooksAsync(cancellationToken);

    [McpServerTool(Name = "excel_live_open_workbook", Idempotent = true)]
    [Description("Open an .xlsx file from disk in the real Excel application (visible to the user), " +
                 "or return it if already open. Launches Excel when needed. Requires installed Excel.")]
    public Task<WorkbookInfo> OpenWorkbook(
        [Description("Path of the workbook file on disk")] string path,
        CancellationToken cancellationToken = default) =>
        live.OpenWorkbookAsync(path, cancellationToken);

    [McpServerTool(Name = "excel_live_read_range", ReadOnly = true, Idempotent = true)]
    [Description("Read live cell values and formulas from a workbook open in Excel. Values reflect the current " +
                 "recalculated state. Range uses A1 notation ('A1', 'B2:D10'); omit to read the used range.")]
    public Task<RangeData> ReadRange(
        [Description("Open workbook name (e.g. 'Book1.xlsx') or full path")] string workbook,
        [Description("Worksheet name")] string sheet,
        [Description("A1 range; omit for the whole used range")] string? range = null,
        CancellationToken cancellationToken = default) =>
        live.ReadRangeAsync(workbook, sheet, range, cancellationToken);

    [McpServerTool(Name = "excel_live_write_range", Destructive = true, Idempotent = false)]
    [Description("Write values into a workbook open in Excel starting at an A1 cell. Changes are visible to the user " +
                 "and formulas recalculate immediately. Values: rectangular rows of number/string/boolean/null; " +
                 "strings starting with '=' become formulas. Overwrites existing cells.")]
    public async Task<object> WriteRange(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet name")] string sheet,
        [Description("Top-left A1 cell to write at, e.g. 'B2'")] string startCell,
        [Description("Rectangular array of rows of cell values")] JsonElement[][] values,
        CancellationToken cancellationToken = default)
    {
        var written = await live.WriteRangeAsync(workbook, sheet, startCell, values, cancellationToken);
        return new { workbook, sheet, writtenRange = written };
    }

    [McpServerTool(Name = "excel_live_save", Idempotent = true)]
    [Description("Save a workbook open in Excel to its file on disk.")]
    public async Task<object> Save(
        [Description("Open workbook name or full path")] string workbook,
        CancellationToken cancellationToken = default)
    {
        await live.SaveAsync(workbook, cancellationToken);
        return new { workbook, saved = true };
    }

    [McpServerTool(Name = "excel_live_close_workbook", Destructive = true, Idempotent = false)]
    [Description("Close a workbook in Excel. Unsaved changes are discarded unless saveChanges is true.")]
    public async Task<object> CloseWorkbook(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Save changes before closing (default false)")] bool saveChanges = false,
        CancellationToken cancellationToken = default)
    {
        await live.CloseWorkbookAsync(workbook, saveChanges, cancellationToken);
        return new { workbook, closed = true };
    }
}
