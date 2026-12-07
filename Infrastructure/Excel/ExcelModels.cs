using System.Text.Json;

namespace OfficeDotNetMCP.Infrastructure.Excel;

/// <summary>Seed for a new worksheet: name plus optional rows of cells written at StartCell.</summary>
public sealed record SheetSeed(string Name, JsonElement[][]? Data = null, string StartCell = "A1");

/// <summary>One cell: value (number, string, boolean or null) and formula text ('=...') if present.</summary>
public sealed record CellData(object? Value, string? Formula);

/// <summary>Rectangular block of cells read from a sheet.</summary>
public sealed record RangeData(string Sheet, string? Range, CellData[][] Rows);

/// <summary>Open workbook description for live mode.</summary>
public sealed record WorkbookInfo(string Name, string Path, string[] Sheets);
