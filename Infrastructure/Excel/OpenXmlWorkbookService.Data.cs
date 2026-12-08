using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeDotNetMCP.Infrastructure.Io;
using OfficeDotNetMCP.Infrastructure.Office;
using static OfficeDotNetMCP.Infrastructure.Excel.CellText;

namespace OfficeDotNetMCP.Infrastructure.Excel;

/// <summary>
/// Stage 3.3: data operations in file mode (find/replace, copy/paste-special, clear).
/// Copy/paste move cell content and styles but do NOT translate relative formula references
/// or copy merges (documented limitation - use the live tools when that matters).
/// </summary>
public sealed partial class OpenXmlWorkbookService
{
    private const int MaxFindResults = 1000;

    public FindResult Find(string path, string? sheet, string query, string lookIn = "values", bool matchCase = false, bool matchEntireCell = false)
    {
        if (string.IsNullOrEmpty(query))
        {
            throw OfficeMcpException.InvalidData("строка поиска пуста");
        }

        var comparison = matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
        var inFormulas = ParseLookIn(lookIn);
        var full = paths.ValidateExistingFile(path);
        using var doc = OpenRead(full);
        var sharedStrings = doc.WorkbookPart!.SharedStringTablePart?.SharedStringTable;

        var matches = new List<FindMatch>();
        var truncated = false;
        foreach (var (name, part) in EnumerateSheets(doc, sheet))
        {
            var sheetData = part.Worksheet!.GetFirstChild<SheetData>();
            if (sheetData is null)
            {
                continue;
            }

            foreach (var cell in sheetData.Elements<Row>().SelectMany(r => r.Elements<Cell>()))
            {
                if (cell.CellReference is null)
                {
                    continue;
                }

                var value = ReadValue(cell, sharedStrings);
                var formula = cell.CellFormula is null ? null : "=" + cell.CellFormula.Text;
                var text = SearchText(value, formula, inFormulas);
                if (text is null || !Matches(text, query, matchEntireCell, comparison))
                {
                    continue;
                }

                matches.Add(new FindMatch(name, cell.CellReference.Value!, value, formula));
                if (matches.Count >= MaxFindResults)
                {
                    truncated = true;
                    return new FindResult(matches.ToArray(), true);
                }
            }
        }

        return new FindResult(matches.ToArray(), truncated);
    }

    public ReplaceResult Replace(string path, string? sheet, string find, string replacement, string lookIn = "formulas", bool matchCase = false, bool matchEntireCell = false)
    {
        if (string.IsNullOrEmpty(find))
        {
            throw OfficeMcpException.InvalidData("строка поиска пуста");
        }

        var comparison = matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
        var inFormulas = ParseLookIn(lookIn);
        var full = paths.ValidateExistingFile(path);
        FileLock.EnsureNotLocked(full);
        using var doc = OpenWrite(full);
        var sharedStrings = doc.WorkbookPart!.SharedStringTablePart?.SharedStringTable;

        var cells = new List<string>();
        var count = 0;
        var truncated = false;
        var anyFormula = false;
        foreach (var (name, part) in EnumerateSheets(doc, sheet))
        {
            var sheetData = part.Worksheet!.GetFirstChild<SheetData>();
            if (sheetData is null)
            {
                continue;
            }

            foreach (var cell in sheetData.Elements<Row>().SelectMany(r => r.Elements<Cell>()).ToList())
            {
                if (cell.CellReference is null)
                {
                    continue;
                }

                var value = ReadValue(cell, sharedStrings);
                var formula = cell.CellFormula is null ? null : "=" + cell.CellFormula.Text;
                var text = SearchText(value, formula, inFormulas);
                if (text is null || !Matches(text, find, matchEntireCell, comparison))
                {
                    continue;
                }

                var newText = matchEntireCell ? replacement : text.Replace(find, replacement, comparison);
                var content = ToCellContent(newText);
                anyFormula |= content is string s && s.StartsWith('=');
                var style = cell.StyleIndex?.Value;
                var replacementCell = BuildCell(cell.CellReference.Value!, content);
                if (style is { } styleValue)
                {
                    replacementCell.StyleIndex = styleValue;
                }

                cell.Parent!.ReplaceChild(replacementCell, cell);
                count++;
                if (cells.Count < MaxFindResults)
                {
                    cells.Add($"{name}!{cell.CellReference.Value}");
                }
                else
                {
                    truncated = true;
                }
            }

            part.Worksheet.Save();
        }

        if (anyFormula)
        {
            MarkFullRecalcOnLoad(doc.WorkbookPart!);
            doc.WorkbookPart!.Workbook!.Save();
        }

        return new ReplaceResult(count, cells.ToArray(), truncated);
    }

    public string CopyRange(string path, string sheet, string source, string destination, string? destSheet = null) =>
        CopyCore(path, sheet, source, destination, destSheet, "all", transpose: false);

    public string PasteSpecial(string path, string sheet, string source, string destination, string paste = "all", bool transpose = false, string? destSheet = null) =>
        CopyCore(path, sheet, source, destination, destSheet, paste, transpose);

    public string ClearRange(string path, string sheet, string range, string mode = "contents")
    {
        var bounds = RangeRef.Parse(range);
        var clearMode = ParseClearMode(mode);
        var full = paths.ValidateExistingFile(path);
        FileLock.EnsureNotLocked(full);
        using var doc = OpenWrite(full);
        var part = GetWorksheetPart(doc, sheet, Path.GetFileName(full));
        var sheetData = part.Worksheet!.GetFirstChild<SheetData>();
        if (sheetData is not null)
        {
            foreach (var cell in CellsInBounds(sheetData, bounds).ToList())
            {
                switch (clearMode)
                {
                    case "all":
                        cell.Remove();
                        break;
                    case "formats":
                        cell.StyleIndex = null;
                        break;
                    default: // contents
                        cell.CellFormula = null;
                        cell.CellValue = null;
                        cell.InlineString = null;
                        cell.DataType = null;
                        break;
                }
            }

            part.Worksheet.Save();
        }

        return bounds.Address;
    }

    private string CopyCore(string path, string sheet, string source, string destination, string? destSheet, string paste, bool transpose)
    {
        var pasteMode = ParsePaste(paste);
        var sourceBounds = RangeRef.Parse(source);
        var destStart = RangeRef.Parse(destination).Start;
        var rows = transpose ? sourceBounds.ColumnCount : sourceBounds.RowCount;
        var columns = transpose ? sourceBounds.RowCount : sourceBounds.ColumnCount;
        var destBounds = RangeRef.FromDimensions(destStart, rows, columns);

        var full = paths.ValidateExistingFile(path);
        FileLock.EnsureNotLocked(full);
        using var doc = OpenWrite(full);
        var sharedStrings = doc.WorkbookPart!.SharedStringTablePart?.SharedStringTable;
        var sourcePart = GetWorksheetPart(doc, sheet, Path.GetFileName(full));
        var destPart = destSheet is null ? sourcePart : GetWorksheetPart(doc, destSheet, Path.GetFileName(full));
        var sourceData = sourcePart.Worksheet!.GetFirstChild<SheetData>() ?? new SheetData();
        var destData = destPart.Worksheet!.GetFirstChild<SheetData>()
            ?? destPart.Worksheet.AppendChild(new SheetData());

        var sourceCells = CellsInBounds(sourceData, sourceBounds)
            .ToDictionary(c => CellRef.Parse(c.CellReference!.Value!), c => c);

        var anyFormula = false;
        for (var r = 0; r < sourceBounds.RowCount; r++)
        {
            for (var c = 0; c < sourceBounds.ColumnCount; c++)
            {
                var sourceRef = new CellRef(sourceBounds.Start.Row + r, sourceBounds.Start.Column + c);
                var destRef = new CellRef(destStart.Row + (transpose ? c : r), destStart.Column + (transpose ? r : c));
                sourceCells.TryGetValue(sourceRef, out var src);

                var srcValue = src is null ? null : ReadValue(src, sharedStrings);
                var srcFormula = src?.CellFormula is null ? null : "=" + src.CellFormula.Text;
                var srcStyle = src?.StyleIndex?.Value;

                var destCell = FindCell(destData, destRef);
                var destValue = destCell is null ? null : ReadValue(destCell, sharedStrings);
                var destFormula = destCell?.CellFormula is null ? null : "=" + destCell.CellFormula.Text;
                var destStyle = destCell?.StyleIndex?.Value;

                object? content;
                uint? style;
                switch (pasteMode)
                {
                    case "formats":
                        content = destFormula is not null ? destFormula : destValue;
                        style = srcStyle;
                        break;
                    case "values":
                        content = srcValue;
                        style = destStyle;
                        break;
                    case "formulas":
                        content = srcFormula is not null ? srcFormula : srcValue;
                        style = destStyle;
                        break;
                    default: // all
                        content = srcFormula is not null ? srcFormula : srcValue;
                        style = srcStyle;
                        break;
                }

                anyFormula |= content is string s && s.StartsWith('=');
                var newCell = BuildCell(destRef.Address, content);
                if (style is { } styleValue)
                {
                    newCell.StyleIndex = styleValue;
                }

                UpsertCell(destData, destRef, newCell);
            }
        }

        if (anyFormula)
        {
            MarkFullRecalcOnLoad(doc.WorkbookPart!);
            doc.WorkbookPart!.Workbook!.Save();
        }

        destPart.Worksheet.Save();
        if (!ReferenceEquals(destPart, sourcePart))
        {
            sourcePart.Worksheet.Save();
        }

        return destBounds.Address;
    }

    private static IEnumerable<(string Name, WorksheetPart Part)> EnumerateSheets(SpreadsheetDocument doc, string? sheet)
    {
        var workbookPart = doc.WorkbookPart!;
        if (sheet is not null)
        {
            return [(sheet, GetWorksheetPart(doc, sheet, ""))];
        }

        return workbookPart.Workbook!.Descendants<Sheet>()
            .Select(s => (s.Name!.Value!, (WorksheetPart)workbookPart.GetPartById(s.Id!)));
    }

    private static IEnumerable<Cell> CellsInBounds(SheetData sheetData, RangeRef bounds) =>
        sheetData.Elements<Row>().SelectMany(r => r.Elements<Cell>())
            .Where(c => c.CellReference is not null)
            .Where(c =>
            {
                var reference = CellRef.Parse(c.CellReference!.Value!);
                return reference.Row >= bounds.Start.Row && reference.Row <= bounds.End.Row
                    && reference.Column >= bounds.Start.Column && reference.Column <= bounds.End.Column;
            });

    private static Cell? FindCell(SheetData sheetData, CellRef reference) =>
        sheetData.Elements<Row>().SelectMany(r => r.Elements<Cell>())
            .FirstOrDefault(c => string.Equals(c.CellReference, reference.Address, StringComparison.OrdinalIgnoreCase));

    private static void UpsertCell(SheetData sheetData, CellRef reference, Cell cell)
    {
        var row = sheetData.Elements<Row>().FirstOrDefault(x => x.RowIndex?.Value == (uint)reference.Row);
        if (row is null)
        {
            row = new Row { RowIndex = (uint)reference.Row };
            var nextRow = sheetData.Elements<Row>().FirstOrDefault(x => x.RowIndex?.Value > (uint)reference.Row);
            if (nextRow is null)
            {
                sheetData.Append(row);
            }
            else
            {
                sheetData.InsertBefore(row, nextRow);
            }
        }

        var existing = row.Elements<Cell>()
            .FirstOrDefault(x => string.Equals(x.CellReference, reference.Address, StringComparison.OrdinalIgnoreCase));
        if (existing is not null)
        {
            row.ReplaceChild(cell, existing);
            return;
        }

        var nextCell = row.Elements<Cell>()
            .FirstOrDefault(x => x.CellReference is not null && CellRef.Parse(x.CellReference.Value!).Column > reference.Column);
        if (nextCell is null)
        {
            row.Append(cell);
        }
        else
        {
            row.InsertBefore(cell, nextCell);
        }
    }

    private static string ParsePaste(string paste) => paste?.ToLowerInvariant() switch
    {
        "all" or null or "" => "all",
        "values" => "values",
        "formulas" => "formulas",
        "formats" => "formats",
        _ => throw OfficeMcpException.InvalidData($"paste должен быть 'all', 'values', 'formulas' или 'formats', получено '{paste}'"),
    };

    private static string ParseClearMode(string mode) => mode?.ToLowerInvariant() switch
    {
        "contents" or null or "" => "contents",
        "formats" => "formats",
        "all" => "all",
        _ => throw OfficeMcpException.InvalidData($"mode должен быть 'contents', 'formats' или 'all', получено '{mode}'"),
    };

    }