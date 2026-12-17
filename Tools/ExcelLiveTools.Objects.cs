using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;
using OfficeDotNetMCP.Infrastructure.Excel;

namespace OfficeDotNetMCP.Tools;

/// <summary>Live-mode object tools (stage 3.5): tables, comments, hyperlinks, charts, images, pivots.</summary>
public sealed partial class ExcelLiveTools
{
    [McpServerTool(Name = "excel_live_create_table", Destructive = true, Idempotent = false)]
    [Description("Turn a range of a workbook open in Excel into a table (ListObject) with an autofilter and a " +
                 "table style. hasHeader=true uses the first row as column names; hasHeader=false makes Excel " +
                 "insert a header row. name must be a valid unique Excel name (auto 'Table{n}' when omitted - " +
                 "always ASCII even in localized Excel). Returns the table description.")]
    public async Task<object> CreateTable(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet")] string sheet,
        [Description("Range including data (and headers when hasHeader=true), e.g. A1:C10")] string range,
        [Description("Table name (letters/digits/._\\, unique in the workbook; auto 'Table{n}' when omitted)")] string? name = null,
        [Description("The first row of the range contains column headers")] bool hasHeader = true,
        [Description("Table style, e.g. 'TableStyleMedium2' (default), 'TableStyleLight9', 'TableStyleDark1'")] string? style = null,
        CancellationToken cancellationToken = default) =>
        await live.CreateTableAsync(workbook, sheet, range, name, hasHeader, style, cancellationToken);

    [McpServerTool(Name = "excel_live_list_tables", ReadOnly = true, Idempotent = true)]
    [Description("List tables (ListObjects) of a workbook open in Excel: sheet, name, range, column names and style.")]
    public async Task<object> ListTables(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Restrict to this worksheet (all sheets when omitted)")] string? sheet = null,
        CancellationToken cancellationToken = default) =>
        new { tables = await live.ListTablesAsync(workbook, sheet, cancellationToken) };

    [McpServerTool(Name = "excel_live_add_table_row", Destructive = true, Idempotent = false)]
    [Description("Append a row to a table of a workbook open in Excel. values must match the column count; " +
                 "omit values for an empty row. A totals row stays at the bottom. Returns the updated table description.")]
    public async Task<object> AddTableRow(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Table name (unique in the workbook)")] string table,
        [Description("Row values in column order (strings, numbers, booleans, null; '=...' becomes a formula)")] JsonElement[]? values = null,
        CancellationToken cancellationToken = default) =>
        await live.AddTableRowAsync(workbook, table, values, cancellationToken);

    [McpServerTool(Name = "excel_live_set_comment", Destructive = true, Idempotent = true)]
    [Description("Set or replace a cell comment (legacy note) in a workbook open in Excel. Empty text deletes " +
                 "the comment. author is applied via Application.UserName and restored afterwards. Returns " +
                 "whether the cell has a comment now.")]
    public async Task<object> SetComment(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet")] string sheet,
        [Description("Cell, e.g. B2")] string cell,
        [Description("Comment text; empty or null deletes the comment")] string? text = null,
        [Description("Comment author (defaults to the current Excel user name)")] string? author = null,
        CancellationToken cancellationToken = default) =>
        new { cell, commented = await live.SetCommentAsync(workbook, sheet, cell, text, author, cancellationToken) };

    [McpServerTool(Name = "excel_live_get_comments", ReadOnly = true, Idempotent = true)]
    [Description("List cell comments (legacy notes) of a workbook open in Excel: sheet, cell, author and text.")]
    public async Task<object> GetComments(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Restrict to this worksheet (all sheets when omitted)")] string? sheet = null,
        CancellationToken cancellationToken = default) =>
        new { comments = await live.GetCommentsAsync(workbook, sheet, cancellationToken) };

    [McpServerTool(Name = "excel_live_set_hyperlink", Destructive = true, Idempotent = true)]
    [Description("Set or replace a cell hyperlink in a workbook open in Excel. url is an absolute URL " +
                 "(https://..., mailto:...) or an internal target starting with '#' (e.g. '#Sheet2!A1'). " +
                 "Empty url removes the hyperlink. display replaces the cell text. Returns whether the cell " +
                 "is linked now.")]
    public async Task<object> SetHyperlink(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet")] string sheet,
        [Description("Cell, e.g. B2")] string cell,
        [Description("Absolute URL, '#Sheet!Cell' internal target, or empty to remove")] string? url = null,
        [Description("Text to show in the cell (defaults to the existing text or the URL)")] string? display = null,
        [Description("Tooltip shown on hover")] string? tooltip = null,
        CancellationToken cancellationToken = default) =>
        new { cell, linked = await live.SetHyperlinkAsync(workbook, sheet, cell, url, display, tooltip, cancellationToken) };

    [McpServerTool(Name = "excel_live_create_chart", Destructive = true, Idempotent = false)]
    [Description("Create an embedded chart in a workbook open in Excel from a data range (first row/column are " +
                 "used as series names/categories by Excel). type: column/column_stacked/bar/line/line_markers/" +
                 "pie/area/scatter. cell anchors the top-left corner (default: right of the data). width/height " +
                 "are in points. Returns the chart description including its generated name.")]
    public async Task<object> CreateChart(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet with the data")] string sheet,
        [Description("Source data range including headers, e.g. A1:B5")] string range,
        [Description("Chart type: column/column_stacked/bar/line/line_markers/pie/area/scatter")] string type,
        [Description("Cell for the chart's top-left corner (default: right of the data)")] string? cell = null,
        [Description("Chart width in points (default 360)")] double width = 360,
        [Description("Chart height in points (default 240)")] double height = 240,
        [Description("Chart title")] string? title = null,
        CancellationToken cancellationToken = default) =>
        await live.CreateChartAsync(workbook, sheet, range, type, cell, width, height, title, cancellationToken);

    [McpServerTool(Name = "excel_live_list_charts", ReadOnly = true, Idempotent = true)]
    [Description("List embedded charts of a workbook open in Excel: sheet, name, type, series count and anchor cell.")]
    public async Task<object> ListCharts(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Restrict to this worksheet (all sheets when omitted)")] string? sheet = null,
        CancellationToken cancellationToken = default) =>
        new { charts = await live.ListChartsAsync(workbook, sheet, cancellationToken) };

    [McpServerTool(Name = "excel_live_export_chart", Destructive = false, Idempotent = false)]
    [Description("Export a chart of a workbook open in Excel to an image file. format: png (default), jpg or gif; " +
                 "the file extension must match. Fails if the target file exists. Returns the exported file path.")]
    public async Task<object> ExportChart(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Chart name (from create_chart/list_charts)")] string name,
        [Description("Target image file path (must not exist)")] string path,
        [Description("Image format: png/jpg/gif (default png)")] string format = "png",
        CancellationToken cancellationToken = default) =>
        new { exported = await live.ExportChartAsync(workbook, name, path, format, cancellationToken) };

    [McpServerTool(Name = "excel_live_insert_image", Destructive = true, Idempotent = false)]
    [Description("Insert a picture file (png/jpg/gif/bmp) into a workbook open in Excel anchored at a cell. " +
                 "width/height in points scale the picture; omit both to keep the native size. Returns the " +
                 "generated shape name.")]
    public async Task<object> InsertImage(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet")] string sheet,
        [Description("Path of the image file")] string imagePath,
        [Description("Cell for the picture's top-left corner, e.g. E2")] string cell,
        [Description("Picture width in points (native size when omitted)")] double? width = null,
        [Description("Picture height in points (native size when omitted)")] double? height = null,
        CancellationToken cancellationToken = default) =>
        new { name = await live.InsertImageAsync(workbook, sheet, imagePath, cell, width, height, cancellationToken), cell };

    [McpServerTool(Name = "excel_live_create_pivot", Destructive = true, Idempotent = false)]
    [Description("Create a pivot table in a workbook open in Excel. sourceRange must include a header row and " +
                 "data; rows/columns/filters are header names placed as row/column/page fields; values are " +
                 "{field, function} pairs with function sum/count/average/min/max. destSheet/destCell place the " +
                 "pivot (use an empty area). Returns the pivot description.")]
    public async Task<object> CreatePivot(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet with the source data")] string sourceSheet,
        [Description("Source range including headers, e.g. A1:C20")] string sourceRange,
        [Description("Worksheet for the pivot table")] string destSheet,
        [Description("Top-left cell of the pivot table, e.g. A1")] string destCell,
        [Description("Pivot table name: letters (incl. Cyrillic), digits, '.', '_', '\\'; first char a letter or '_' (auto 'PivotTable{n}' when omitted)")] string? name = null,
        [Description("Header names to place as row fields")] string[]? rows = null,
        [Description("Header names to place as column fields")] string[]? columns = null,
        [Description("Value fields: {field, function} with function sum/count/average/min/max")] PivotValueSpec[]? values = null,
        [Description("Header names to place as report filters")] string[]? filters = null,
        CancellationToken cancellationToken = default) =>
        await live.CreatePivotAsync(workbook, sourceSheet, sourceRange, destSheet, destCell, name, rows, columns, values, filters, cancellationToken);

    [McpServerTool(Name = "excel_live_refresh_pivot", Destructive = false, Idempotent = true)]
    [Description("Refresh one pivot table by name, or all pivot tables of a workbook open in Excel, picking up " +
                 "source data changes. Returns the number of refreshed pivots.")]
    public async Task<object> RefreshPivot(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Pivot table name (all pivots when omitted)")] string? name = null,
        CancellationToken cancellationToken = default) =>
        new { refreshed = await live.RefreshPivotAsync(workbook, name, cancellationToken) };
}
