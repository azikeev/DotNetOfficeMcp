using System.ComponentModel;
using ModelContextProtocol.Server;
using OfficeDotNetMCP.Infrastructure.Excel;

namespace OfficeDotNetMCP.Tools;

/// <summary>Live-mode data tools (stage 3.3): find/replace, copy/paste-special, clear, sort, filter, remove duplicates.</summary>
public sealed partial class ExcelLiveTools
{
    [McpServerTool(Name = "excel_live_find", ReadOnly = true, Idempotent = true)]
    [Description("Find cells containing text in a workbook open in Excel. lookIn='values' searches displayed values, " +
                 "'formulas' searches formula text and constants. The query is matched literally: *, ? and ~ are " +
                 "not wildcards. Returns matching cells (sheet, address, value, formula) in row order; formula is " +
                 "reported only for cells that really contain a formula; truncated=true when capped at 1000.")]
    public Task<FindResult> Find(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Text to find (substring unless matchEntireCell)")] string query,
        [Description("Worksheet to search; all sheets when omitted")] string? sheet = null,
        [Description("'values' (default) or 'formulas'")] string lookIn = "values",
        [Description("Case-sensitive search")] bool matchCase = false,
        [Description("Match the whole cell instead of a substring")] bool matchEntireCell = false,
        CancellationToken cancellationToken = default) =>
        live.FindAsync(workbook, sheet, query, lookIn, matchCase, matchEntireCell, cancellationToken);

    [McpServerTool(Name = "excel_live_replace", Destructive = true, Idempotent = false)]
    [Description("Find and replace text in a workbook open in Excel. lookIn='formulas' (default) edits formula text and " +
                 "constants; 'values' matches displayed values and rewrites matched cells as constants. find is " +
                 "matched literally (*, ? and ~ are not wildcards). An explicit whole-cell replacement starting " +
                 "with '=' becomes a formula; a partial edit of a text constant stays text. Returns the replaced " +
                 "count and up to 1000 addresses. More than 10000 prepared edits are rejected before writing.")]
    public Task<ReplaceResult> Replace(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Text to find")] string find,
        [Description("Replacement text ('=...' becomes a formula)")] string replacement,
        [Description("Worksheet to search; all sheets when omitted")] string? sheet = null,
        [Description("'formulas' (default) or 'values'")] string lookIn = "formulas",
        [Description("Case-sensitive search")] bool matchCase = false,
        [Description("Replace the whole cell instead of a substring")] bool matchEntireCell = false,
        CancellationToken cancellationToken = default) =>
        live.ReplaceAsync(workbook, sheet, find, replacement, lookIn, matchCase, matchEntireCell, cancellationToken);

    [McpServerTool(Name = "excel_live_copy_range", Destructive = true, Idempotent = false)]
    [Description("Copy a range to a destination top-left cell in a workbook open in Excel (full copy: values, formulas, " +
                 "formats, merges). Excel adjusts relative formula references. Returns the destination range.")]
    public async Task<object> CopyRange(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Source worksheet")] string sheet,
        [Description("Source range, e.g. A1:B3")] string source,
        [Description("Destination top-left cell or range, e.g. D1")] string destination,
        [Description("Destination worksheet; same as source when omitted")] string? destSheet = null,
        CancellationToken cancellationToken = default) =>
        new { destination = await live.CopyRangeAsync(workbook, sheet, source, destination, destSheet, cancellationToken) };

    [McpServerTool(Name = "excel_live_paste_special", Destructive = true, Idempotent = false)]
    [Description("Copy a range to a destination with a paste mode in a workbook open in Excel: all (default), values, " +
                 "formulas or formats; transpose swaps rows/columns. Excel adjusts relative formula references. " +
                 "Returns the destination range.")]
    public async Task<object> PasteSpecial(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Source worksheet")] string sheet,
        [Description("Source range, e.g. A1:B3")] string source,
        [Description("Destination top-left cell or range, e.g. D1")] string destination,
        [Description("'all' (default), 'values', 'formulas' or 'formats'")] string paste = "all",
        [Description("Transpose rows and columns")] bool transpose = false,
        [Description("Destination worksheet; same as source when omitted")] string? destSheet = null,
        CancellationToken cancellationToken = default) =>
        new { destination = await live.PasteSpecialAsync(workbook, sheet, source, destination, paste, transpose, destSheet, cancellationToken) };

    [McpServerTool(Name = "excel_live_clear_range", Destructive = true, Idempotent = true)]
    [Description("Clear a range in a workbook open in Excel: contents (default, keeps formatting), formats (keeps values) " +
                 "or all (values, formulas and formatting). Returns the cleared range.")]
    public async Task<object> ClearRange(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet")] string sheet,
        [Description("Range to clear, e.g. A1:C3")] string range,
        [Description("'contents' (default), 'formats' or 'all'")] string mode = "contents",
        CancellationToken cancellationToken = default) =>
        new { cleared = await live.ClearRangeAsync(workbook, sheet, range, mode, cancellationToken) };

    [McpServerTool(Name = "excel_live_sort", Destructive = true, Idempotent = false)]
    [Description("Sort rows of a range in a workbook open in Excel by one or more column keys (in priority order). " +
                 "hasHeader=true keeps the first row in place. Returns the sorted range.")]
    public async Task<object> Sort(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet")] string sheet,
        [Description("Range to sort, e.g. A1:C10")] string range,
        [Description("Sort keys: [{column:'A', ascending:true}, ...] in priority order")] SortKey[] keys,
        [Description("First row is a header and stays in place")] bool hasHeader = false,
        CancellationToken cancellationToken = default) =>
        new { sorted = await live.SortAsync(workbook, sheet, range, keys, hasHeader, cancellationToken) };

    [McpServerTool(Name = "excel_live_filter", Destructive = true, Idempotent = false)]
    [Description("Apply or clear an AutoFilter on a range or table (ListObject) in a workbook open in Excel. Provide column+criteria1 to filter " +
                 "(criteria1 like '>5', 'apple', '*text*'; optional criteria2 with op='and'/'or'). Omit criteria to " +
                 "report the current status; clear=true removes the filter (a range contained in a table targets the entire table). Returns {autoFilter, filtered, range}.")]
    public Task<FilterResult> Filter(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet")] string sheet,
        [Description("Range including the header row, e.g. A1:C10")] string range,
        [Description("Column letter to filter, e.g. B")] string? column = null,
        [Description("First criterion, e.g. '>5' or 'apple'")] string? criteria1 = null,
        [Description("Optional second criterion")] string? criteria2 = null,
        [Description("'and' (default) or 'or' between criteria")] string op = "and",
        [Description("Remove the AutoFilter entirely")] bool clear = false,
        CancellationToken cancellationToken = default) =>
        live.FilterAsync(workbook, sheet, range, column, criteria1, criteria2, op, clear, cancellationToken);

    [McpServerTool(Name = "excel_live_remove_duplicates", Destructive = true, Idempotent = false)]
    [Description("Remove duplicate rows from a range in a workbook open in Excel, comparing the given column letters. " +
                 "hasHeader=true keeps the first row. Returns {removedRows, remainingRows}.")]
    public Task<RemoveDuplicatesResult> RemoveDuplicates(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet")] string sheet,
        [Description("Range to de-duplicate, e.g. A1:C10")] string range,
        [Description("Column letters to compare, e.g. ['A','B']")] string[] columns,
        [Description("First row is a header and stays in place")] bool hasHeader = false,
        CancellationToken cancellationToken = default) =>
        live.RemoveDuplicatesAsync(workbook, sheet, range, columns, hasHeader, cancellationToken);
}
