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
public sealed partial class ExcelLiveTools(ExcelLiveService live)
{
    [McpServerTool(Name = "excel_live_list_workbooks", ReadOnly = true, Idempotent = true)]
    [Description("List workbooks currently open in Excel, with their sheets. Returns an empty list when Excel is not running.")]
    public Task<WorkbookInfo[]> ListWorkbooks(CancellationToken cancellationToken = default) =>
        live.ListWorkbooksAsync(cancellationToken);

    [McpServerTool(Name = "excel_live_create_workbook", Idempotent = false)]
    [Description("Create a NEW workbook in the real Excel application (visible to the user); launches Excel when needed. " +
                 "With path, saves it to disk as .xlsx immediately (fails if the file already exists); without path " +
                 "the workbook stays unsaved until excel_live_save is called with a path. " +
                 "Each sheet may include seed data: rows of cells (number, string, boolean or null); " +
                 "strings starting with '=' become formulas and recalculate immediately. " +
                 "Returns name, full path and sheet names; use the name to address the workbook in other excel_live_* tools.")]
    public Task<WorkbookInfo> CreateWorkbook(
        [Description("Optional .xlsx path to save the new workbook to (must not exist)")] string? path = null,
        [Description("Sheets to create; defaults to a single empty 'Sheet1'")] SheetSeed[]? sheets = null,
        CancellationToken cancellationToken = default) =>
        live.CreateWorkbookAsync(path, sheets, cancellationToken);

    [McpServerTool(Name = "excel_live_open_workbook", Idempotent = true)]
    [Description("Open an .xlsx file from disk in the real Excel application (visible to the user), " +
                 "or return it if already open. Launches Excel when needed. Requires installed Excel.")]
    public Task<WorkbookInfo> OpenWorkbook(
        [Description("Path of the workbook file on disk")] string path,
        CancellationToken cancellationToken = default) =>
        live.OpenWorkbookAsync(path, cancellationToken);

    [McpServerTool(Name = "excel_live_read_range", ReadOnly = true, Idempotent = true)]
    [Description("Read live cell values and formulas from a workbook open in Excel. Values reflect the current " +
                 "recalculated state. formula is reported only for cells that really contain a formula; " +
                 "literal text starting with '=' is returned as a value with formula=null. " +
                 "Range uses A1 notation ('A1', 'B2:D10'); omit to read the used range. " +
                 "Up to 250000 cells as whole rows. Range is the page, requestedRange the input bounds. " +
                 "If truncated, pass nextRange as range. No snapshot across calls.")]
    public Task<RangeData> ReadRange(
        [Description("Open workbook name (e.g. 'Book1.xlsx') or full path")] string workbook,
        [Description("Worksheet name")] string sheet,
        [Description("A1 range; omit for the whole used range")] string? range = null,
        CancellationToken cancellationToken = default) =>
        live.ReadRangeAsync(workbook, sheet, range, cancellationToken);

    [McpServerTool(Name = "excel_live_write_range", Destructive = true, Idempotent = false)]
    [Description("Write values into a workbook open in Excel starting at an A1 cell. Changes are visible to the user " +
                 "and formulas recalculate immediately. Values: rectangular rows of number/string/boolean/null; " +
                 "strings starting with '=' become formulas. Overwrites existing cells. " +
                 "Set formula2=true to write modern dynamic-array formulas (spill) without implicit-intersection '@'.")]
    public async Task<object> WriteRange(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet name")] string sheet,
        [Description("Top-left A1 cell to write at, e.g. 'B2'")] string startCell,
        [Description("Rectangular array of rows of cell values")] JsonElement[][] values,
        [Description("Write formulas via Formula2 (dynamic arrays, default false)")] bool formula2 = false,
        CancellationToken cancellationToken = default)
    {
        var written = await live.WriteRangeAsync(workbook, sheet, startCell, values, formula2, cancellationToken);
        return new { workbook, sheet, writtenRange = written };
    }

    [McpServerTool(Name = "excel_live_save", Idempotent = true)]
    [Description("Save a workbook open in Excel to its file on disk. With path, saves the workbook to a new .xlsx " +
                 "file (save-as; the target must not exist) — required for workbooks that were never saved.")]
    public async Task<object> Save(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Optional new .xlsx path to save to (save-as; must not exist)")] string? path = null,
        CancellationToken cancellationToken = default)
    {
        await live.SaveAsync(workbook, path, cancellationToken);
        if (path is null)
        {
            return new { workbook, saved = true };
        }

        return new { workbook, saved = true, path };
    }

    [McpServerTool(Name = "excel_live_close_workbook", Destructive = true, Idempotent = false)]
    [Description("Close a workbook in Excel. Unsaved changes are discarded unless saveChanges is true. " +
                 "Closing the last open workbook also quits Excel when the server launched it; " +
                 "an Excel instance the user opened themselves is left running.")]
    public async Task<object> CloseWorkbook(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Save changes before closing (default false)")] bool saveChanges = false,
        CancellationToken cancellationToken = default)
    {
        await live.CloseWorkbookAsync(workbook, saveChanges, cancellationToken);
        return new { workbook, closed = true };
    }

    [McpServerTool(Name = "excel_live_evaluate", ReadOnly = true, Idempotent = true)]
    [Description("Evaluate an Excel expression against the current data of an open workbook WITHOUT modifying any cell. " +
                 "Use English function names and commas, e.g. '=SUM(A1:A10)/2'. Returns a scalar, an error text " +
                 "(like '#DIV/0!') or a rectangular grid for array results.")]
    public Task<EvaluationResult> Evaluate(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet the expression is evaluated against")] string sheet,
        [Description("Excel expression, e.g. '=SUM(A1:A10)*2'")] string expression,
        CancellationToken cancellationToken = default) =>
        live.EvaluateAsync(workbook, sheet, expression, cancellationToken);

    [McpServerTool(Name = "excel_live_recalculate", Idempotent = true)]
    [Description("Recalculate formulas. Scope: a range (needs sheet+workbook), a sheet, a workbook, or the whole " +
                 "application when workbook is omitted. fullRebuild=true rebuilds the dependency tree (application-wide). " +
                 "Optionally switch the application calculation mode: 'automatic' or 'manual'.")]
    public Task<RecalcResult> Recalculate(
        [Description("Open workbook name or full path; omit to recalculate the whole application")] string? workbook = null,
        [Description("Worksheet name; omit for the whole workbook")] string? sheet = null,
        [Description("A1 range; omit for the whole sheet")] string? range = null,
        [Description("Full rebuild of the dependency tree (application-wide, default false)")] bool fullRebuild = false,
        [Description("Set calculation mode: 'automatic' or 'manual'; omit to keep current")] string? mode = null,
        CancellationToken cancellationToken = default) =>
        live.RecalculateAsync(workbook, sheet, range, fullRebuild, mode, cancellationToken);

    [McpServerTool(Name = "excel_live_get_formulas", ReadOnly = true, Idempotent = true)]
    [Description("Page through formula cells with values and spill ranges in sheet, row, column order. " +
                 "When truncated, pass nextIndex as startIndex. No snapshot across calls.")]
    public Task<ExcelPage<FormulaCell>> GetFormulas(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet name; omit for all sheets")] string? sheet = null,
        [Description("Zero-based match index")] long startIndex = 0,
        [Description("Page size, 1 to 2000")] int maxResults = 2000,
        CancellationToken cancellationToken = default) =>
        live.GetFormulasAsync(workbook, sheet, startIndex, maxResults, cancellationToken);

    [McpServerTool(Name = "excel_live_trace_dependencies", ReadOnly = true, Idempotent = true)]
    [Description("Trace formula dependencies of a cell: precedents (cells it reads) and dependents (cells that read it). " +
                 "Direct mode returns local addresses. allLevels=true follows same-sheet links (2000 per direction). " +
                 "crossSheetReferences checks for '!' in the starting formula only. Dependents on other sheets are not discovered.")]
    public Task<DependencyTrace> TraceDependencies(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet name")] string sheet,
        [Description("A1 cell to trace, e.g. 'B10'")] string cell,
        [Description("Walk all dependency levels instead of direct links (default false)")] bool allLevels = false,
        CancellationToken cancellationToken = default) =>
        live.TraceDependenciesAsync(workbook, sheet, cell, allLevels, cancellationToken);

    [McpServerTool(Name = "excel_live_find_errors", ReadOnly = true, Idempotent = true)]
    [Description("Page through Excel errors (formulas and constants) in sheet, row, column order. " +
                 "When truncated, pass nextIndex as startIndex. No snapshot across calls.")]
    public Task<ExcelPage<CellError>> FindErrors(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet name; omit for all sheets")] string? sheet = null,
        [Description("Zero-based match index")] long startIndex = 0,
        [Description("Page size, 1 to 2000")] int maxResults = 2000,
        CancellationToken cancellationToken = default) =>
        live.FindErrorsAsync(workbook, sheet, startIndex, maxResults, cancellationToken);

    [McpServerTool(Name = "excel_live_fill_range", Destructive = true, Idempotent = false)]
    [Description("AutoFill: extend formulas/values from a source range into a larger destination range that contains it " +
                 "(e.g. source 'A1', destination 'A1:A10' fills down with relative reference shifts). Overwrites destination cells.")]
    public async Task<object> FillRange(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet name")] string sheet,
        [Description("Source A1 range")] string source,
        [Description("Destination A1 range; must contain the source")] string destination,
        CancellationToken cancellationToken = default)
    {
        var filled = await live.FillRangeAsync(workbook, sheet, source, destination, cancellationToken);
        return new { workbook, sheet, filledRange = filled };
    }

    [McpServerTool(Name = "excel_live_goal_seek", Destructive = true, Idempotent = false)]
    [Description("Goal seek: find the input value of changingCell that makes the formula in cell equal targetValue. " +
                 "Modifies changingCell. Returns success=false when Excel cannot converge.")]
    public Task<GoalSeekResult> GoalSeek(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet name")] string sheet,
        [Description("A1 cell containing the formula")] string cell,
        [Description("Desired result of the formula")] double targetValue,
        [Description("A1 input cell to adjust")] string changingCell,
        CancellationToken cancellationToken = default) =>
        live.GoalSeekAsync(workbook, sheet, cell, targetValue, changingCell, cancellationToken);

    [McpServerTool(Name = "excel_live_list_names", ReadOnly = true, Idempotent = true)]
    [Description("List defined names of an open workbook: name, reference ('=...') and scope (null = workbook, otherwise sheet name).")]
    public Task<NamedRange[]> ListNames(
        [Description("Open workbook name or full path")] string workbook,
        CancellationToken cancellationToken = default) =>
        live.ListNamesAsync(workbook, cancellationToken);

    [McpServerTool(Name = "excel_live_define_name", Idempotent = true)]
    [Description("Define (or overwrite) a named range in an open workbook, e.g. name='Sales', refersTo='Sheet1!$A$1:$A$10'. " +
                 "Names make formulas readable: '=SUM(Sales)'. Optionally scope the name to a sheet.")]
    public Task<NamedRange> DefineName(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Name to define (letters/digits/._\\, not cell-like)")] string name,
        [Description("Reference, e.g. 'Sheet1!$A$1:$A$10' or '=Sheet1!$A$1'")] string refersTo,
        [Description("Scope the name to this sheet; omit for workbook scope")] string? sheet = null,
        CancellationToken cancellationToken = default) =>
        live.DefineNameAsync(workbook, name, refersTo, sheet, cancellationToken);

    [McpServerTool(Name = "excel_live_delete_name", Destructive = true, Idempotent = true)]
    [Description("Delete a defined name from an open workbook. Formulas using it will show #NAME?.")]
    public async Task<object> DeleteName(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Name to delete")] string name,
        [Description("Sheet scope of the name; omit for workbook scope")] string? sheet = null,
        CancellationToken cancellationToken = default)
    {
        await live.DeleteNameAsync(workbook, name, sheet, cancellationToken);
        return new { workbook, name, deleted = true };
    }
}
