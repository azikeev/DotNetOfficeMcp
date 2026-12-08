using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace OfficeDotNetMCP.Tools;

/// <summary>File-mode object tools (stage 3.5): tables, comments (notes), hyperlinks.</summary>
public sealed partial class ExcelFileTools
{
    [McpServerTool(Name = "excel_file_create_table", Destructive = true, Idempotent = false)]
    [Description("Turn a range of an .xlsx file on disk into a table (ListObject) with an autofilter and a " +
                 "table style. hasHeader=true uses the first row as column names (empty cells become Column{n}, " +
                 "duplicates get suffixes); hasHeader=false inserts a header row above the range. name must be a " +
                 "valid unique Excel name (auto 'Table{n}' when omitted). The range must not overlap existing " +
                 "tables. Returns the table description.")]
    public object CreateTable(
        [Description("Path of the .xlsx file")] string path,
        [Description("Worksheet")] string sheet,
        [Description("Range including data (and headers when hasHeader=true), e.g. A1:C10")] string range,
        [Description("Table name (letters/digits/._\\, unique in the workbook; auto 'Table{n}' when omitted)")] string? name = null,
        [Description("The first row of the range contains column headers")] bool hasHeader = true,
        [Description("Table style, e.g. 'TableStyleMedium2' (default), 'TableStyleLight9', 'TableStyleDark1'")] string? style = null) =>
        workbooks.CreateTable(path, sheet, range, name, hasHeader, style);

    [McpServerTool(Name = "excel_file_list_tables", ReadOnly = true, Idempotent = true)]
    [Description("List tables (ListObjects) of an .xlsx file on disk: sheet, name, range, column names and style.")]
    public object ListTables(
        [Description("Path of the .xlsx file")] string path,
        [Description("Restrict to this worksheet (all sheets when omitted)")] string? sheet = null) =>
        new { tables = workbooks.ListTables(path, sheet) };

    [McpServerTool(Name = "excel_file_add_table_row", Destructive = true, Idempotent = false)]
    [Description("Append a row to a table of an .xlsx file on disk and extend the table range (and autofilter). " +
                 "values must match the column count; omit values for an empty row. A totals row stays at the " +
                 "bottom. Returns the updated table description.")]
    public object AddTableRow(
        [Description("Path of the .xlsx file")] string path,
        [Description("Table name (unique in the workbook)")] string table,
        [Description("Row values in column order (strings, numbers, booleans, null; '=...' becomes a formula)")] JsonElement[]? values = null) =>
        workbooks.AddTableRow(path, table, values);

    [McpServerTool(Name = "excel_file_set_comment", Destructive = true, Idempotent = true)]
    [Description("Set or replace a cell comment (legacy note) in an .xlsx file on disk. Empty text deletes the " +
                 "comment. author defaults to 'OfficeDotNetMCP'. Returns whether the cell has a comment now.")]
    public object SetComment(
        [Description("Path of the .xlsx file")] string path,
        [Description("Worksheet")] string sheet,
        [Description("Cell, e.g. B2")] string cell,
        [Description("Comment text; empty or null deletes the comment")] string? text = null,
        [Description("Comment author (default 'OfficeDotNetMCP')")] string? author = null) =>
        new { cell, commented = workbooks.SetComment(path, sheet, cell, text, author) };

    [McpServerTool(Name = "excel_file_get_comments", ReadOnly = true, Idempotent = true)]
    [Description("List cell comments (legacy notes) of an .xlsx file on disk: sheet, cell, author and text.")]
    public object GetComments(
        [Description("Path of the .xlsx file")] string path,
        [Description("Restrict to this worksheet (all sheets when omitted)")] string? sheet = null) =>
        new { comments = workbooks.GetComments(path, sheet) };

    [McpServerTool(Name = "excel_file_set_hyperlink", Destructive = true, Idempotent = true)]
    [Description("Set or replace a cell hyperlink in an .xlsx file on disk. url is an absolute URL " +
                 "(https://..., mailto:..., file path as file:///...) or an internal target starting with '#' " +
                 "(e.g. '#Sheet2!A1'). Empty url removes the hyperlink. display replaces the cell text " +
                 "(style preserved). Returns whether the cell is linked now.")]
    public object SetHyperlink(
        [Description("Path of the .xlsx file")] string path,
        [Description("Worksheet")] string sheet,
        [Description("Cell, e.g. B2")] string cell,
        [Description("Absolute URL, '#Sheet!Cell' internal target, or empty to remove")] string? url = null,
        [Description("Text to show in the cell (defaults to the existing text or the URL)")] string? display = null,
        [Description("Tooltip shown on hover")] string? tooltip = null) =>
        new { cell, linked = workbooks.SetHyperlink(path, sheet, cell, url, display, tooltip) };
}
