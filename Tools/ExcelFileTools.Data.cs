using System.ComponentModel;
using ModelContextProtocol.Server;
using OfficeDotNetMCP.Infrastructure.Excel;

namespace OfficeDotNetMCP.Tools;

/// <summary>File-mode data tools (stage 3.3): find/replace, copy/paste-special, clear.</summary>
public sealed partial class ExcelFileTools
{
    [McpServerTool(Name = "excel_file_find", ReadOnly = true, Idempotent = true)]
    [Description("Find cells containing text in an .xlsx file on disk. lookIn='values' searches cached values " +
                 "(formula results), 'formulas' searches formula text and constants. The query is matched literally: " +
                 "*, ? and ~ are not wildcards. Returns matching cells (sheet, address, value, formula); " +
                 "truncated=true when capped at 1000.")]
    public FindResult Find(
        [Description("Path of the .xlsx file")] string path,
        [Description("Text to find (substring unless matchEntireCell)")] string query,
        [Description("Worksheet to search; all sheets when omitted")] string? sheet = null,
        [Description("'values' (default) or 'formulas'")] string lookIn = "values",
        [Description("Case-sensitive search")] bool matchCase = false,
        [Description("Match the whole cell instead of a substring")] bool matchEntireCell = false) =>
        workbooks.Find(path, sheet, query, lookIn, matchCase, matchEntireCell);

    [McpServerTool(Name = "excel_file_replace", Destructive = true, Idempotent = false)]
    [Description("Find and replace text in an .xlsx file on disk. lookIn='formulas' (default) edits formula text " +
                 "and constants; 'values' matches cached values and rewrites matched cells as constants. find is " +
                 "matched literally (*, ? and ~ are not wildcards). An explicit whole-cell replacement starting " +
                 "with '=' becomes a formula; a partial edit of a text constant stays text. Returns the replaced " +
                 "count and cells.")]
    public ReplaceResult Replace(
        [Description("Path of the .xlsx file")] string path,
        [Description("Text to find")] string find,
        [Description("Replacement text ('=...' becomes a formula)")] string replacement,
        [Description("Worksheet to search; all sheets when omitted")] string? sheet = null,
        [Description("'formulas' (default) or 'values'")] string lookIn = "formulas",
        [Description("Case-sensitive search")] bool matchCase = false,
        [Description("Replace the whole cell instead of a substring")] bool matchEntireCell = false) =>
        workbooks.Replace(path, sheet, find, replacement, lookIn, matchCase, matchEntireCell);

    [McpServerTool(Name = "excel_file_copy_range", Destructive = true, Idempotent = false)]
    [Description("Copy a range to a destination top-left cell in an .xlsx file on disk (values, formulas, formats; " +
                 "the source stays intact). Relative formula references are NOT translated and merges are NOT copied. " +
                 "Returns the destination range.")]
    public object CopyRange(
        [Description("Path of the .xlsx file")] string path,
        [Description("Source worksheet")] string sheet,
        [Description("Source range, e.g. A1:B3")] string source,
        [Description("Destination top-left cell or range, e.g. D1")] string destination,
        [Description("Destination worksheet; same as source when omitted")] string? destSheet = null) =>
        new { destination = workbooks.CopyRange(path, sheet, source, destination, destSheet) };

    [McpServerTool(Name = "excel_file_paste_special", Destructive = true, Idempotent = false)]
    [Description("Copy a range to a destination with a paste mode in an .xlsx file on disk: all (default), values, " +
                 "formulas or formats; transpose swaps rows/columns. Relative formula references are NOT translated. " +
                 "Returns the destination range.")]
    public object PasteSpecial(
        [Description("Path of the .xlsx file")] string path,
        [Description("Source worksheet")] string sheet,
        [Description("Source range, e.g. A1:B3")] string source,
        [Description("Destination top-left cell or range, e.g. D1")] string destination,
        [Description("'all' (default), 'values', 'formulas' or 'formats'")] string paste = "all",
        [Description("Transpose rows and columns")] bool transpose = false,
        [Description("Destination worksheet; same as source when omitted")] string? destSheet = null) =>
        new { destination = workbooks.PasteSpecial(path, sheet, source, destination, paste, transpose, destSheet) };

    [McpServerTool(Name = "excel_file_clear_range", Destructive = true, Idempotent = true)]
    [Description("Clear a range in an .xlsx file on disk: contents (default, keeps formatting), formats (keeps values) " +
                 "or all (values, formulas and formatting). Returns the cleared range.")]
    public object ClearRange(
        [Description("Path of the .xlsx file")] string path,
        [Description("Worksheet")] string sheet,
        [Description("Range to clear, e.g. A1:C3")] string range,
        [Description("'contents' (default), 'formats' or 'all'")] string mode = "contents") =>
        new { cleared = workbooks.ClearRange(path, sheet, range, mode) };
}
