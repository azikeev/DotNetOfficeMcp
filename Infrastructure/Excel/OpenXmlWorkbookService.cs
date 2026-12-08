using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeDotNetMCP.Infrastructure.Io;
using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Excel;

/// <summary>
/// File-mode Excel operations on .xlsx via Open XML - no installed Office required.
/// Strings starting with '=' are written as formulas; the workbook is marked for
/// full recalculation on load so Excel computes them when the file is opened.
/// </summary>
public sealed partial class OpenXmlWorkbookService(PathGuard paths)
{
    public string CreateWorkbook(string path, IReadOnlyList<SheetSeed>? sheets = null)
    {
        var full = paths.ValidateFilePath(path);
        if (File.Exists(full))
        {
            throw OfficeMcpException.FileAlreadyExists(full);
        }

        var seeds = sheets is null or { Count: 0 } ? [new SheetSeed("Sheet1")] : sheets;
        foreach (var seed in seeds)
        {
            ValidateSheetName(seed.Name);
        }

        if (seeds.Select(s => s.Name).Distinct(StringComparer.OrdinalIgnoreCase).Count() != seeds.Count)
        {
            throw OfficeMcpException.InvalidData("имена листов должны быть уникальны");
        }

        Directory.CreateDirectory(Path.GetDirectoryName(full)!);

        using var doc = SpreadsheetDocument.Create(full, SpreadsheetDocumentType.Workbook);
        var workbookPart = doc.AddWorkbookPart();
        workbookPart.Workbook = new Workbook();
        var sheetsElement = workbookPart.Workbook.AppendChild(new Sheets());

        uint sheetId = 1;
        var anyFormula = false;
        foreach (var seed in seeds)
        {
            var worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
            worksheetPart.Worksheet = new Worksheet(new SheetData());
            sheetsElement.Append(new Sheet
            {
                Id = workbookPart.GetIdOfPart(worksheetPart),
                SheetId = sheetId++,
                Name = seed.Name,
            });

            if (seed.Data is { Length: > 0 })
            {
                var grid = JsonCell.ToGrid(seed.Data);
                var start = CellRef.Parse(seed.StartCell);
                anyFormula |= WriteGrid((SheetData)worksheetPart.Worksheet.FirstChild!, start, grid);
                worksheetPart.Worksheet.Save();
            }
        }

        if (anyFormula)
        {
            MarkFullRecalcOnLoad(workbookPart);
        }

        workbookPart.Workbook.Save();
        return full;
    }

    public string[] ListSheets(string path)
    {
        var full = paths.ValidateExistingFile(path);
        using var doc = OpenRead(full);
        return doc.WorkbookPart!.Workbook!.Descendants<Sheet>()
            .Select(s => s.Name!.Value!)
            .ToArray();
    }

    public string AddSheet(string path, string name, int? position = null)
    {
        ValidateSheetName(name);
        var full = paths.ValidateExistingFile(path);
        FileLock.EnsureNotLocked(full);

        using var doc = OpenWrite(full);
        var workbookPart = doc.WorkbookPart!;
        var sheetsElement = workbookPart.Workbook!.GetFirstChild<Sheets>()
            ?? workbookPart.Workbook.AppendChild(new Sheets());

        if (sheetsElement.Elements<Sheet>().Any(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase)))
        {
            throw OfficeMcpException.InvalidData($"лист '{name}' уже существует");
        }

        var worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
        worksheetPart.Worksheet = new Worksheet(new SheetData());
        worksheetPart.Worksheet.Save();

        var sheet = new Sheet
        {
            Id = workbookPart.GetIdOfPart(worksheetPart),
            SheetId = sheetsElement.Elements<Sheet>().Select(s => s.SheetId?.Value ?? 0).DefaultIfEmpty(0u).Max() + 1,
            Name = name,
        };

        var existing = sheetsElement.Elements<Sheet>().ToList();
        if (position is { } pos)
        {
            if (pos < 1 || pos > existing.Count + 1)
            {
                throw OfficeMcpException.InvalidData($"позиция должна быть от 1 до {existing.Count + 1}");
            }

            if (pos <= existing.Count)
            {
                sheetsElement.InsertBefore(sheet, existing[pos - 1]);
            }
            else
            {
                sheetsElement.Append(sheet);
            }
        }
        else
        {
            sheetsElement.Append(sheet);
        }

        workbookPart.Workbook.Save();
        return name;
    }

    public RangeData ReadRange(string path, string sheet, string? range = null)
    {
        var full = paths.ValidateExistingFile(path);
        using var doc = OpenRead(full);
        var worksheetPart = GetWorksheetPart(doc, sheet, Path.GetFileName(full));
        var sheetData = worksheetPart.Worksheet!.GetFirstChild<SheetData>() ?? new SheetData();
        var sharedStrings = doc.WorkbookPart!.SharedStringTablePart?.SharedStringTable;

        RangeRef bounds;
        if (range is null)
        {
            var used = ComputeUsedRange(sheetData);
            if (used is null)
            {
                return new RangeData(sheet, null, []);
            }

            bounds = used.Value;
        }
        else
        {
            bounds = RangeRef.Parse(range);
        }

        var cells = sheetData.Elements<Row>()
            .SelectMany(r => r.Elements<Cell>())
            .Where(c => c.CellReference is not null)
            .Select(c => (Ref: CellRef.Parse(c.CellReference!.Value!), Cell: c))
            .Where(x => x.Ref.Row >= bounds.Start.Row && x.Ref.Row <= bounds.End.Row
                     && x.Ref.Column >= bounds.Start.Column && x.Ref.Column <= bounds.End.Column)
            .ToDictionary(x => x.Ref, x => x.Cell);

        var rows = new CellData[bounds.RowCount][];
        for (var r = 0; r < bounds.RowCount; r++)
        {
            rows[r] = new CellData[bounds.ColumnCount];
            for (var c = 0; c < bounds.ColumnCount; c++)
            {
                if (cells.TryGetValue(new CellRef(bounds.Start.Row + r, bounds.Start.Column + c), out var cell))
                {
                    var formula = cell.CellFormula is null ? null : "=" + cell.CellFormula.Text;
                    rows[r][c] = new CellData(ReadValue(cell, sharedStrings), formula);
                }
                else
                {
                    rows[r][c] = new CellData(null, null);
                }
            }
        }

        return new RangeData(sheet, bounds.Address, rows);
    }

    public string WriteRange(string path, string sheet, string startCell, System.Text.Json.JsonElement[][] values)
    {
        var full = paths.ValidateExistingFile(path);
        FileLock.EnsureNotLocked(full);

        var grid = JsonCell.ToGrid(values);
        var start = CellRef.Parse(startCell);
        var bounds = RangeRef.FromDimensions(start, grid.GetLength(0), grid.GetLength(1));

        using var doc = OpenWrite(full);
        var worksheetPart = GetWorksheetPart(doc, sheet, Path.GetFileName(full));
        var sheetData = worksheetPart.Worksheet!.GetFirstChild<SheetData>();
        if (sheetData is null)
        {
            sheetData = worksheetPart.Worksheet.AppendChild(new SheetData());
        }

        if (WriteGrid(sheetData, start, grid))
        {
            MarkFullRecalcOnLoad(doc.WorkbookPart!);
            doc.WorkbookPart!.Workbook!.Save();
        }

        worksheetPart.Worksheet.Save();
        return bounds.Address;
    }

    public string? GetUsedRange(string path, string sheet)
    {
        var full = paths.ValidateExistingFile(path);
        using var doc = OpenRead(full);
        var worksheetPart = GetWorksheetPart(doc, sheet, Path.GetFileName(full));
        var sheetData = worksheetPart.Worksheet!.GetFirstChild<SheetData>() ?? new SheetData();
        return ComputeUsedRange(sheetData)?.Address;
    }

    internal static void ValidateSheetName(string name)
    {
        if (string.IsNullOrWhiteSpace(name) || name.Length > 31)
        {
            throw OfficeMcpException.InvalidSheetName(name, "длина должна быть от 1 до 31 символа");
        }

        if (name.IndexOfAny(['[', ']', ':', '*', '?', '/', '\\']) >= 0)
        {
            throw OfficeMcpException.InvalidSheetName(name, "содержит запрещённые символы");
        }

        if (name.StartsWith('\'') || name.EndsWith('\''))
        {
            throw OfficeMcpException.InvalidSheetName(name, "не должно начинаться или заканчиваться апострофом");
        }
    }

    private static SpreadsheetDocument OpenRead(string path)
    {
        try
        {
            return SpreadsheetDocument.Open(path, isEditable: false);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            throw OfficeMcpException.FileLockedByExcel(path);
        }
    }

    private static SpreadsheetDocument OpenWrite(string path)
    {
        try
        {
            return SpreadsheetDocument.Open(path, isEditable: true);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            throw OfficeMcpException.FileLockedByExcel(path);
        }
    }

    private static WorksheetPart GetWorksheetPart(SpreadsheetDocument doc, string sheetName, string workbookLabel)
    {
        var workbookPart = doc.WorkbookPart
            ?? throw OfficeMcpException.InvalidData("файл не является книгой Excel");
        var sheet = workbookPart.Workbook!.Descendants<Sheet>()
            .FirstOrDefault(s => string.Equals(s.Name, sheetName, StringComparison.OrdinalIgnoreCase))
            ?? throw OfficeMcpException.SheetNotFound(sheetName, workbookLabel);
        return (WorksheetPart)workbookPart.GetPartById(sheet.Id!);
    }

    private static RangeRef? ComputeUsedRange(SheetData sheetData)
    {
        int minRow = int.MaxValue, minCol = int.MaxValue, maxRow = 0, maxCol = 0;
        foreach (var cell in sheetData.Elements<Row>().SelectMany(r => r.Elements<Cell>()))
        {
            if (cell.CellReference is null ||
                (cell.CellValue is null && cell.CellFormula is null && cell.InlineString is null))
            {
                continue;
            }

            var reference = CellRef.Parse(cell.CellReference.Value!);
            minRow = Math.Min(minRow, reference.Row);
            minCol = Math.Min(minCol, reference.Column);
            maxRow = Math.Max(maxRow, reference.Row);
            maxCol = Math.Max(maxCol, reference.Column);
        }

        return maxRow == 0 ? null : new RangeRef(new CellRef(minRow, minCol), new CellRef(maxRow, maxCol));
    }

    /// <summary>Writes the grid into SheetData keeping rows/cells in document order. Returns true if any formula was written.</summary>
    private static bool WriteGrid(SheetData sheetData, CellRef start, object?[,] grid)
    {
        var anyFormula = false;
        for (var r = 0; r < grid.GetLength(0); r++)
        {
            var rowIndex = (uint)(start.Row + r);
            var row = sheetData.Elements<Row>().FirstOrDefault(x => x.RowIndex?.Value == rowIndex);
            if (row is null)
            {
                row = new Row { RowIndex = rowIndex };
                var nextRow = sheetData.Elements<Row>().FirstOrDefault(x => x.RowIndex?.Value > rowIndex);
                if (nextRow is null)
                {
                    sheetData.Append(row);
                }
                else
                {
                    sheetData.InsertBefore(row, nextRow);
                }
            }

            for (var c = 0; c < grid.GetLength(1); c++)
            {
                var reference = new CellRef(start.Row + r, start.Column + c);
                var value = grid[r, c];
                anyFormula |= value is string s && s.StartsWith('=');

                var cell = BuildCell(reference.Address, value);
                var existing = row.Elements<Cell>()
                    .FirstOrDefault(x => string.Equals(x.CellReference, reference.Address, StringComparison.OrdinalIgnoreCase));
                if (existing is not null)
                {
                    row.ReplaceChild(cell, existing);
                }
                else
                {
                    var nextCell = row.Elements<Cell>()
                        .FirstOrDefault(x => x.CellReference is not null &&
                            CellRef.Parse(x.CellReference.Value!).Column > reference.Column);
                    if (nextCell is null)
                    {
                        row.Append(cell);
                    }
                    else
                    {
                        row.InsertBefore(cell, nextCell);
                    }
                }
            }
        }

        return anyFormula;
    }

    private static Cell BuildCell(string reference, object? value)
    {
        var cell = new Cell { CellReference = reference };
        switch (value)
        {
            case null:
                break;
            case bool b:
                cell.DataType = CellValues.Boolean;
                cell.CellValue = new CellValue(b ? "1" : "0");
                break;
            case double d:
                cell.CellValue = new CellValue(d.ToString("R", CultureInfo.InvariantCulture));
                break;
            case string s when s.StartsWith('='):
                cell.CellFormula = new CellFormula(s[1..]);
                break;
            case string s:
                cell.DataType = CellValues.InlineString;
                cell.InlineString = new InlineString(new Text(s));
                break;
        }

        return cell;
    }

    private static object? ReadValue(Cell cell, SharedStringTable? sharedStrings)
    {
        var dataType = cell.DataType?.Value;
        if (dataType == CellValues.InlineString)
        {
            return cell.InlineString?.Text?.Text ?? "";
        }

        var text = cell.CellValue?.InnerText;
        if (text is null)
        {
            return null;
        }

        if (dataType == CellValues.SharedString)
        {
            return sharedStrings?.ElementAt(int.Parse(text, CultureInfo.InvariantCulture)).InnerText ?? text;
        }

        if (dataType == CellValues.Boolean)
        {
            return text == "1";
        }

        if (dataType == CellValues.String || dataType == CellValues.Error)
        {
            return text;
        }

        return double.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out var number) ? number : text;
    }

    private static void MarkFullRecalcOnLoad(WorkbookPart workbookPart)
    {
        workbookPart.Workbook!.CalculationProperties ??= new CalculationProperties();
        workbookPart.Workbook.CalculationProperties.FullCalculationOnLoad = true;
    }
}
