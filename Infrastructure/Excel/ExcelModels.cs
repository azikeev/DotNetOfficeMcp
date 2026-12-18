using System.Text.Json;

namespace OfficeDotNetMCP.Infrastructure.Excel;

/// <summary>Seed for a new worksheet: name plus optional rows of cells written at StartCell.</summary>
public sealed record SheetSeed(string Name, JsonElement[][]? Data = null, string StartCell = "A1");

/// <summary>One cell: value (number, string, boolean or null) and formula text ('=...') if present.</summary>
public sealed record CellData(object? Value, string? Formula);

/// <summary>Rectangular block of cells read from a sheet.</summary>
public sealed record RangeData(string Sheet, string? Range, CellData[][] Rows,
    string? RequestedRange = null, bool Truncated = false, string? NextRange = null);

/// <summary>Open workbook description for live mode.</summary>
public sealed record WorkbookInfo(string Name, string Path, string[] Sheets);

/// <summary>One formula cell: address, formula text ('=...'), current/cached value and spill range if any.</summary>
public sealed record FormulaCell(string Sheet, string Cell, string Formula, object? Value, string? SpillRange = null);

/// <summary>One cell with an error value (#REF!, #DIV/0!, ...).</summary>
public sealed record CellError(string Sheet, string Cell, string Error, string? Formula);

/// <summary>Defined name: name, reference ('=...') and scope (null = workbook, otherwise sheet name).</summary>
public sealed record NamedRange(string Name, string RefersTo, string? Scope);

/// <summary>Result of formula dependency tracing for one cell.</summary>
public sealed record DependencyTrace(
    string Cell,
    string[] Precedents,
    string[] Dependents,
    string? CircularReference,
    bool CrossSheetReferences,
    bool Truncated);

/// <summary>Result of evaluating an expression without modifying cells: scalar, error text or a grid.</summary>
public sealed record EvaluationResult(string Expression, object? Value);

/// <summary>Result of recalculating: what was recalculated and the resulting application calculation mode.</summary>
public sealed record RecalcResult(string Scope, string CalculationMode);

/// <summary>Result of goal seek: whether it converged and the found input value.</summary>
public sealed record GoalSeekResult(bool Success, double? ChangingCellValue);

/// <summary>Result of changing sheet visibility.</summary>
public sealed record SheetVisibilityResult(string Sheet, bool Visible);

/// <summary>Result of freezing panes: top-left unfrozen cell, or null when panes are unfrozen.</summary>
public sealed record FreezePanesResult(string Sheet, string? Cell);

/// <summary>One find match: sheet, cell address, current value and formula ('=...') if present.</summary>
public sealed record FindMatch(string Sheet, string Cell, object? Value, string? Formula);

/// <summary>Find result: matches (capped) and whether the cap was reached.</summary>
public sealed record FindResult(FindMatch[] Matches, bool Truncated);

/// <summary>Replace result: number of replaced cells and their 'Sheet!Cell' addresses (capped).</summary>
public sealed record ReplaceResult(int ReplacedCount, string[] Cells, bool Truncated);

/// <summary>Result of toggling/applying an AutoFilter: dropdowns present, any active criteria, filter range.</summary>
public sealed record FilterResult(string Sheet, bool AutoFilter, bool Filtered, string? Range);

/// <summary>Result of removing duplicate rows: how many were removed and how many data rows remain.</summary>
public sealed record RemoveDuplicatesResult(int RemovedRows, int RemainingRows);

/// <summary>One sort key: a column letter and direction (ascending by default).</summary>
public sealed record SortKey(string Column, bool Ascending = true);

/// <summary>
/// Optional cell format attributes for set_format. A null member leaves that attribute unchanged;
/// colors are '#RRGGBB' hex; horizontal/vertical/borderStyle are named tokens (see tool descriptions).
/// </summary>
public sealed record CellFormatSpec(
    bool? Bold = null,
    bool? Italic = null,
    bool? Underline = null,
    string? FontName = null,
    double? FontSize = null,
    string? FontColor = null,
    string? FillColor = null,
    string? Horizontal = null,
    string? Vertical = null,
    bool? WrapText = null,
    string? BorderStyle = null,
    string? BorderColor = null);

/// <summary>
/// Conditional formatting rule for set_conditional_format. Type is 'cell_is', 'color_scale',
/// 'data_bar' or 'clear'. cell_is uses Operator + Formula1/Formula2 + Bold/FontColor/FillColor;
/// color_scale uses Colors (2 or 3 hex); data_bar uses Color (single hex).
/// </summary>
public sealed record ConditionalFormatSpec(
    string Type,
    string? Operator = null,
    string? Formula1 = null,
    string? Formula2 = null,
    bool? Bold = null,
    string? FontColor = null,
    string? FillColor = null,
    string[]? Colors = null,
    string? Color = null);

/// <summary>
/// Data validation rule for set_data_validation. Type is 'list', 'whole', 'decimal', 'text_length',
/// 'date', 'time', 'custom' or 'clear'. ShowDropdown maps to the (inverted) XML showDropDown attribute.
/// </summary>
public sealed record DataValidationSpec(
    string Type,
    string? Operator = null,
    string? Formula1 = null,
    string? Formula2 = null,
    bool AllowBlank = true,
    bool ShowDropdown = true,
    string? ErrorTitle = null,
    string? ErrorMessage = null,
    string? InputTitle = null,
    string? InputMessage = null);

/// <summary>Table (ListObject) description returned by create_table / list_tables / add_table_row.</summary>
public sealed record TableInfo(string Sheet, string Name, string Range, string[] Columns, string? Style);

/// <summary>Cell comment (legacy note) returned by get_comments.</summary>
public sealed record CommentInfo(string Sheet, string Cell, string Author, string Text);

/// <summary>Chart description returned by create_chart / list_charts.</summary>
public sealed record ChartInfo(string Sheet, string Name, string ChartType, int SeriesCount, string? TopLeftCell);

/// <summary>Pivot value field: aggregation function is sum/count/average/min/max.</summary>
public sealed record PivotValueSpec(string Field, string Function = "sum");

/// <summary>Pivot table description returned by create_pivot.</summary>
public sealed record PivotInfo(string Sheet, string Name, string Range);

/// <summary>
/// Workbook metadata returned by get_properties / set_properties. Created/Modified are
/// read-only ISO 8601 UTC timestamps managed by Excel. Custom values are string, number,
/// boolean or an ISO 8601 string for date-valued properties.
/// </summary>
public sealed record WorkbookProperties(
    string? Title,
    string? Subject,
    string? Author,
    string? Keywords,
    string? Description,
    string? Category,
    string? Company,
    string? Manager,
    string? LastModifiedBy,
    string? Created,
    string? Modified,
    IReadOnlyDictionary<string, object?> Custom);

/// <summary>
/// Metadata update for set_properties: only non-null fields change; an empty string clears
/// a built-in property. Custom values: string/number/boolean; null deletes the property.
/// </summary>
public sealed record PropertiesSpec(
    string? Title = null,
    string? Subject = null,
    string? Author = null,
    string? Keywords = null,
    string? Description = null,
    string? Category = null,
    string? Company = null,
    string? Manager = null,
    IReadOnlyDictionary<string, JsonElement>? Custom = null);
