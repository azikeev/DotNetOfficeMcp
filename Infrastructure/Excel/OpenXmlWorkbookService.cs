using System.Globalization;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeDotNetMCP.Infrastructure.Io;
using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Excel;

/// <summary>Sheet names captured inside the same edit that changed them, so the response is a
/// consistent snapshot of the operation rather than a separate later read (R18-11).</summary>
internal sealed record SheetChangeResult(string Path, string[] Sheets);

/// <summary>
/// File-mode Excel operations on .xlsx via Open XML - no installed Office required.
/// Strings starting with '=' are written as formulas; the workbook is marked for
/// full recalculation on load so Excel computes them when the file is opened.
/// </summary>
public sealed partial class OpenXmlWorkbookService(PathGuard paths)
{
    private readonly int _maxReadCells = ExcelRangeLimits.MaxReadCells;

    internal OpenXmlWorkbookService(PathGuard paths, int maxReadCells) : this(paths)
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxReadCells);
        _maxReadCells = maxReadCells;
    }

    public string CreateWorkbook(string path, IReadOnlyList<SheetSeed>? sheets = null) =>
        CreateWorkbookWithSheets(path, sheets).Path;

    internal SheetChangeResult CreateWorkbookWithSheets(string path, IReadOnlyList<SheetSeed>? sheets = null)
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

        AtomicFile.Create(full, temp =>
        {
            using var doc = SpreadsheetDocument.Create(temp, SpreadsheetDocumentType.Workbook);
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
                    ExcelRangeLimits.CheckDense(grid.GetLength(0), grid.GetLength(1));
                    RangeRef.FromDimensions(start, grid.GetLength(0), grid.GetLength(1));
                    anyFormula |= WriteGrid((SheetData)worksheetPart.Worksheet.FirstChild!, start, grid);
                    worksheetPart.Worksheet.Save();
                }
            }

            if (anyFormula)
            {
                MarkFullRecalcOnLoad(workbookPart);
            }

            workbookPart.Workbook.Save();
        });
        return new SheetChangeResult(full, seeds.Select(s => s.Name).ToArray());
    }

    public string[] ListSheets(string path)
    {
        var full = paths.ValidateExistingFile(path);
        using var doc = OpenRead(full);
        var book = doc.WorkbookPart!;
        return book.Workbook!.Descendants<Sheet>()
            .Select(s =>
            {
                ResolveSheetPart(book, s);
                return s.Name!.Value!;
            })
            .ToArray();
    }

    public string AddSheet(string path, string name, int? position = null)
    {
        AddSheetWithSheets(path, name, position);
        return name;
    }

    internal SheetChangeResult AddSheetWithSheets(string path, string name, int? position = null)
    {
        ValidateSheetName(name);
        var full = paths.ValidateExistingFile(path);
        FileLock.EnsureNotLocked(full);

        var names = AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var workbookPart = doc.WorkbookPart!;
            EnsureWorkbookStructureEditable(workbookPart.Workbook!);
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

            var newOrder = sheetsElement.Elements<Sheet>().ToList();
            RemapLocalNames(workbookPart, oldOrder: existing, newOrder: newOrder);
            InvalidateStructureChangeCaches(workbookPart,
                existing.Select(s => s.Name!.Value!).ToArray(),
                newOrder.Select(s => s.Name!.Value!).ToArray());
            MarkFullRecalcOnLoad(workbookPart);
            workbookPart.Workbook.Save();
            return sheetsElement.Elements<Sheet>().Select(s => s.Name!.Value!).ToArray();
        });
        return new SheetChangeResult(full, names);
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

        var requested = bounds.Address;
        (bounds, var next) = ExcelRangeLimits.ReadPage(bounds, _maxReadCells, live: false);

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

        return new RangeData(sheet, bounds.Address, rows, requested, next != null, next);
    }

    public string WriteRange(string path, string sheet, string startCell, System.Text.Json.JsonElement[][] values)
    {
        var full = paths.ValidateExistingFile(path);
        FileLock.EnsureNotLocked(full);

        var grid = JsonCell.ToGrid(values);
        var start = CellRef.Parse(startCell);
        ExcelRangeLimits.CheckDense(grid.GetLength(0), grid.GetLength(1));
        var bounds = RangeRef.FromDimensions(start, grid.GetLength(0), grid.GetLength(1));

        return AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var worksheetPart = GetWorksheetPart(doc, sheet, Path.GetFileName(full));
            EnsureSheetEditable(worksheetPart);
            EnsureArrayEditAllowed(worksheetPart, bounds);
            var sheetData = worksheetPart.Worksheet!.GetFirstChild<SheetData>();
            if (sheetData is null)
            {
                sheetData = worksheetPart.Worksheet.AppendChild(new SheetData());
            }

            WriteGrid(sheetData, start, grid);
            worksheetPart.Worksheet.Save();
            // Written values may feed formulas elsewhere: drop dependent caches until Excel recalculates.
            var changes = new WorkbookChanges();
            changes.AddRange(sheet, bounds);
            FinishChanges(doc, changes);
            return bounds.Address;
        });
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
            throw FileErrors.Classify(path, ex);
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
            throw FileErrors.Classify(path, ex);
        }
    }

    private static WorksheetPart GetWorksheetPart(SpreadsheetDocument doc, string sheetName, string workbookLabel)
    {
        var workbookPart = doc.WorkbookPart
            ?? throw OfficeMcpException.InvalidData("файл не является книгой Excel");
        var sheet = workbookPart.Workbook!.Descendants<Sheet>()
            .FirstOrDefault(s => string.Equals(s.Name, sheetName, StringComparison.OrdinalIgnoreCase))
            ?? throw OfficeMcpException.SheetNotFound(sheetName, workbookLabel);
        if (ResolveSheetPart(workbookPart, sheet) is not WorksheetPart worksheetPart)
        {
            throw OfficeMcpException.InvalidData($"лист '{sheetName}' не является рабочим листом (сетка недоступна)");
        }

        ValidateCellAddresses(worksheetPart);
        return worksheetPart;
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

        // Rows and grid rows are both ascending: a single forward pointer replaces
        // per-row/per-cell scans, so the merge is O(existing + written) instead of O(existing * written).
        var rows = sheetData.Elements<Row>().ToList();
        var rowPtr = 0;
        for (var r = 0; r < grid.GetLength(0); r++)
        {
            var rowIndex = (uint)(start.Row + r);
            while (rowPtr < rows.Count && (rows[rowPtr].RowIndex?.Value ?? 0) < rowIndex)
            {
                rowPtr++;
            }

            Row row;
            if (rowPtr < rows.Count && rows[rowPtr].RowIndex?.Value == rowIndex)
            {
                row = rows[rowPtr];
            }
            else
            {
                row = new Row { RowIndex = rowIndex };
                if (rowPtr < rows.Count)
                {
                    sheetData.InsertBefore(row, rows[rowPtr]);
                }
                else
                {
                    sheetData.Append(row);
                }
            }

            var cells = row.Elements<Cell>().ToList();
            var columns = cells.Select(x => x.CellReference is null ? 0 : CellRef.Parse(x.CellReference.Value!).Column).ToList();
            var cellPtr = 0;
            for (var c = 0; c < grid.GetLength(1); c++)
            {
                var reference = new CellRef(start.Row + r, start.Column + c);
                var value = grid[r, c];
                anyFormula |= value is string s && s.StartsWith('=');

                var cell = BuildCell(reference.Address, value);
                while (cellPtr < cells.Count && columns[cellPtr] < reference.Column)
                {
                    cellPtr++;
                }

                if (cellPtr < cells.Count && columns[cellPtr] == reference.Column)
                {
                    var existing = cells[cellPtr];
                    // Keep the cell's formatting (number format, borders, fill) when replacing content.
                    if (existing.StyleIndex is not null)
                    {
                        cell.StyleIndex = existing.StyleIndex;
                    }

                    row.ReplaceChild(cell, existing);
                }
                else if (cellPtr < cells.Count)
                {
                    row.InsertBefore(cell, cells[cellPtr]);
                }
                else
                {
                    row.Append(cell);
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
            case LiteralText literal:
                cell.DataType = CellValues.InlineString;
                cell.InlineString = new InlineString(new Text(literal.Text));
                break;
            case CellErrorText error:
                cell.DataType = CellValues.Error;
                cell.CellValue = new CellValue(error.Text);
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

    /// <summary>Existing cell text carried through a copy: never reinterpreted as a formula.</summary>
    private sealed record LiteralText(string Text);

    /// <summary>Excel error value carried through a copy: keeps type e instead of becoming text.</summary>
    private sealed record CellErrorText(string Text);

    private static object? ReadValue(Cell cell, SharedStringTable? sharedStrings)
    {
        var dataType = cell.DataType?.Value;
        if (dataType == CellValues.InlineString)
        {
            return cell.InlineString is { } inline ? ReadTextWithRuns(inline) : "";
        }

        var text = cell.CellValue?.InnerText;
        if (text is null)
        {
            return null;
        }

        if (dataType == CellValues.SharedString)
        {
            if (!int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var index)
                || index < 0 || sharedStrings?.Elements<SharedStringItem>().ElementAtOrDefault(index) is not { } item)
            {
                throw OfficeMcpException.InvalidData(
                    $"ячейка {cell.CellReference}: неверная ссылка '{text}' на sharedStrings.xml; восстановите книгу в Excel");
            }
            return ReadTextWithRuns(item);
        }

        if (dataType == CellValues.Boolean)
        {
            return text == "1";
        }

        if (dataType == CellValues.String || dataType == CellValues.Error)
        {
            return text;
        }

        if (!double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number))
            return text;
        if (!double.IsFinite(number))
            throw OfficeMcpException.InvalidData($"Ячейка {cell.CellReference}: недопустимое числовое значение.");
        return number;
    }

    /// <summary>Plain text of an InlineString or SharedStringItem: Text and Runs in order,
    /// phonetic annotations excluded (they are not part of the cell text).</summary>
    private static string ReadTextWithRuns(OpenXmlElement container)
    {
        var builder = new StringBuilder();
        foreach (var child in container.ChildElements)
        {
            switch (child)
            {
                case Text t:
                    builder.Append(t.Text);
                    break;
                case Run run:
                    foreach (var runText in run.Elements<Text>())
                    {
                        builder.Append(runText.Text);
                    }
                    break;
            }
        }

        return builder.ToString();
    }

    private static void MarkFullRecalcOnLoad(WorkbookPart workbookPart)
    {
        workbookPart.Workbook!.CalculationProperties ??= new CalculationProperties();
        workbookPart.Workbook.CalculationProperties.FullCalculationOnLoad = true;
    }
}
