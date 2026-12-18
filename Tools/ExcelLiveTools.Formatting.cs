using System.ComponentModel;
using ModelContextProtocol.Server;
using OfficeDotNetMCP.Infrastructure.Excel;

namespace OfficeDotNetMCP.Tools;

/// <summary>Live-mode formatting tools (stage 3.4): number format, cell format, conditional format, data validation.</summary>
public sealed partial class ExcelLiveTools
{
    [McpServerTool(Name = "excel_live_set_number_format", Destructive = true, Idempotent = true)]
    [Description("Set the number format of a range in a workbook open in Excel using a locale-independent format code " +
                 "(e.g. '0.00', '#,##0', '0%', 'yyyy-mm-dd', '@'). For a whole column use A1:A1048576. Returns the range.")]
    public async Task<object> SetNumberFormat(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet")] string sheet,
        [Description("Range to format, e.g. B2:B10")] string range,
        [Description("Excel number format code, e.g. '0.00' or '#,##0'")] string format,
        CancellationToken cancellationToken = default) =>
        new { formatted = await live.SetNumberFormatAsync(workbook, sheet, range, format, cancellationToken) };

    [McpServerTool(Name = "excel_live_set_format", Destructive = true, Idempotent = true)]
    [Description("Set cell formatting of a range in a workbook open in Excel. Only the provided attributes change; " +
                 "others are preserved. Colors are '#RRGGBB'. horizontal: general/left/center/right/justify/fill; " +
                 "vertical: top/center/bottom/justify; borderStyle: none/thin/medium/thick/dashed/dotted/double/hair " +
                 "(applied to the range's borders). For a whole column use A1:A1048576. Returns the range.")]
    public async Task<object> SetFormat(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet")] string sheet,
        [Description("Range to format, e.g. A1:C1")] string range,
        [Description("Bold text")] bool? bold = null,
        [Description("Italic text")] bool? italic = null,
        [Description("Underline text")] bool? underline = null,
        [Description("Font name, e.g. 'Calibri'")] string? fontName = null,
        [Description("Font size in points (1..409)")] double? fontSize = null,
        [Description("Font color '#RRGGBB'")] string? fontColor = null,
        [Description("Solid fill color '#RRGGBB'")] string? fillColor = null,
        [Description("Horizontal alignment: general/left/center/right/justify/fill")] string? horizontal = null,
        [Description("Vertical alignment: top/center/bottom/justify")] string? vertical = null,
        [Description("Wrap text within the cell")] bool? wrapText = null,
        [Description("Border style: none/thin/medium/thick/dashed/dotted/double/hair")] string? borderStyle = null,
        [Description("Border color '#RRGGBB' (default black)")] string? borderColor = null,
        CancellationToken cancellationToken = default) =>
        new { formatted = await live.SetFormatAsync(workbook, sheet, range,
            new CellFormatSpec(bold, italic, underline, fontName, fontSize, fontColor, fillColor,
                horizontal, vertical, wrapText, borderStyle, borderColor), cancellationToken) };

    [McpServerTool(Name = "excel_live_set_conditional_format", Destructive = true, Idempotent = false)]
    [Description("Add or clear a conditional formatting rule on a range in a workbook open in Excel. type='cell_is' " +
                 "compares cell values (op: greater/less/equal/not_equal/greater_or_equal/less_or_equal/between/not_between " +
                 "with formula1/formula2) and applies bold/fontColor/fillColor; 'color_scale' uses colors (2 or 3 hex); " +
                 "'data_bar' uses color (single hex); 'clear' removes all rules on the range. Returns the range.")]
    public async Task<object> SetConditionalFormat(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet")] string sheet,
        [Description("Range to apply the rule to, e.g. B2:B10")] string range,
        [Description("'cell_is', 'color_scale', 'data_bar' or 'clear'")] string type,
        [Description("Comparison operator for cell_is")] string? op = null,
        [Description("First formula/value for cell_is, e.g. '5' or 'B1'")] string? formula1 = null,
        [Description("Second formula/value for between/not_between")] string? formula2 = null,
        [Description("Bold the matching cells (cell_is)")] bool? bold = null,
        [Description("Font color '#RRGGBB' for matching cells (cell_is)")] string? fontColor = null,
        [Description("Fill color '#RRGGBB' for matching cells (cell_is)")] string? fillColor = null,
        [Description("2 or 3 hex colors for color_scale, low to high")] string[]? colors = null,
        [Description("Bar color '#RRGGBB' for data_bar")] string? color = null,
        CancellationToken cancellationToken = default) =>
        new { formatted = await live.SetConditionalFormatAsync(workbook, sheet, range,
            new ConditionalFormatSpec(type, op, formula1, formula2, bold, fontColor, fillColor, colors, color), cancellationToken) };

    [McpServerTool(Name = "excel_live_set_data_validation", Destructive = true, Idempotent = false)]
    [Description("Add or clear a data validation rule on a range in a workbook open in Excel. type='list' (formula1 is a " +
                 "comma-separated list or a range like '=$D$1:$D$5'), 'whole'/'decimal'/'text_length'/'date'/'time' " +
                 "(op + formula1/formula2), 'custom' (formula1 is a formula), or 'clear'. showDropdown=false hides the " +
                 "in-cell list arrow. Optional error/input messages. Replaces existing validation on the range. Returns the range.")]
    public async Task<object> SetDataValidation(
        [Description("Open workbook name or full path")] string workbook,
        [Description("Worksheet")] string sheet,
        [Description("Range to validate, e.g. B2:B10")] string range,
        [Description("'list', 'whole', 'decimal', 'text_length', 'date', 'time', 'custom' or 'clear'")] string type,
        [Description("Operator: between/not_between/equal/not_equal/greater/less/greater_or_equal/less_or_equal")] string? op = null,
        [Description("First formula/value (list items, range, or bound)")] string? formula1 = null,
        [Description("Second formula/value for between/not_between")] string? formula2 = null,
        [Description("Allow blank cells")] bool allowBlank = true,
        [Description("Show the in-cell dropdown for list validation")] bool showDropdown = true,
        [Description("Error alert title")] string? errorTitle = null,
        [Description("Error alert message")] string? errorMessage = null,
        [Description("Input prompt title")] string? inputTitle = null,
        [Description("Input prompt message")] string? inputMessage = null,
        CancellationToken cancellationToken = default) =>
        new { validated = await live.SetDataValidationAsync(workbook, sheet, range,
            new DataValidationSpec(type, op, formula1, formula2, allowBlank, showDropdown,
                errorTitle, errorMessage, inputTitle, inputMessage), cancellationToken) };
}
