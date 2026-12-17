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
        return AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var sharedStrings = doc.WorkbookPart!.SharedStringTablePart?.SharedStringTable;

            var cells = new List<string>();
            var count = 0;
            var truncated = false;
            var changes = new WorkbookChanges();
            foreach (var (name, part) in EnumerateSheets(doc, sheet))
            {
                var sheetData = part.Worksheet!.GetFirstChild<SheetData>();
                if (sheetData is null)
                {
                    continue;
                }

                // R20-08: one index per sheet, checked for every match before any cell is rebuilt.
                var arrayIndex = ArrayIndex.Build(part);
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
                    object? content;
                    if (!matchEntireCell && cell.CellFormula is null && value is string)
                    {
                        // A partial edit of a text constant stays literal text: leading zeros and
                        // boolean-looking results must not be reinterpreted as a number or boolean.
                        content = new LiteralText(newText);
                    }
                    else
                    {
                        content = ToCellContent(newText);
                        if (!matchEntireCell && cell.CellFormula is null && content is string literal && literal.StartsWith('='))
                        {
                            content = new LiteralText(literal);
                        }
                    }
                    var cellPos = CellRef.Parse(cell.CellReference.Value!);
                    arrayIndex.EnsureWritable(new RangeRef(cellPos, cellPos));
                    var style = cell.StyleIndex?.Value;
                    var replacementCell = BuildCell(cell.CellReference.Value!, content);
                    if (cell.CellFormula is { } original && replacementCell.CellFormula is { } edited
                        && original.FormulaType?.Value == CellFormulaValues.Array)
                    {
                        // Only the expression changed. Keep the CSE definition and dynamic-array metadata.
                        var definition = (CellFormula)original.CloneNode(true);
                        definition.Text = edited.Text;
                        replacementCell.CellFormula = definition;
                        replacementCell.CellMetaIndex = cell.CellMetaIndex?.Value;
                    }

                    if (style is { } styleValue)
                    {
                        replacementCell.StyleIndex = styleValue;
                    }

                    cell.Parent!.ReplaceChild(replacementCell, cell);
                    count++;
                    changes.AddCell(name, cell.CellReference.Value!);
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

            FinishChanges(doc, changes);
            return new ReplaceResult(count, cells.ToArray(), truncated);
        });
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
        return AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var part = GetWorksheetPart(doc, sheet, Path.GetFileName(full));
            var changes = new WorkbookChanges();
            if (clearMode != "formats")
            {
                EnsureArrayEditAllowed(part, bounds);
            }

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
                            if (cell.CellFormula is not null) cell.CellMetaIndex = null;
                            cell.CellFormula = null;
                            cell.CellValue = null;
                            cell.InlineString = null;
                            cell.DataType = null;
                            break;
                    }
                }

                part.Worksheet.Save();

                if (clearMode != "formats")
                {
                    changes.AddRange(sheet, bounds);
                }
            }

            FinishChanges(doc, changes);
            return bounds.Address;
        });
    }

    private string CopyCore(string path, string sheet, string source, string destination, string? destSheet, string paste, bool transpose)
    {
        var pasteMode = ParsePaste(paste);
        var sourceBounds = RangeRef.Parse(source);
        var destStart = RangeRef.Parse(destination).Start;
        var rows = transpose ? sourceBounds.ColumnCount : sourceBounds.RowCount;
        var columns = transpose ? sourceBounds.RowCount : sourceBounds.ColumnCount;
        ExcelRangeLimits.CheckDense(rows, columns);
        var destBounds = RangeRef.FromDimensions(destStart, rows, columns);

        var full = paths.ValidateExistingFile(path);
        FileLock.EnsureNotLocked(full);
        return AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var sharedStrings = doc.WorkbookPart!.SharedStringTablePart?.SharedStringTable;
            var sourcePart = GetWorksheetPart(doc, sheet, Path.GetFileName(full));
            var destPart = destSheet is null ? sourcePart : GetWorksheetPart(doc, destSheet, Path.GetFileName(full));
            if (pasteMode != "formats")
            {
                EnsureArrayEditAllowed(destPart, destBounds);
            }

            var sourceData = sourcePart.Worksheet!.GetFirstChild<SheetData>() ?? new SheetData();
            var destData = destPart.Worksheet!.GetFirstChild<SheetData>()
                ?? destPart.Worksheet.AppendChild(new SheetData());

            var sourceCells = CellsInBounds(sourceData, sourceBounds)
                .ToDictionary(c => CellRef.Parse(c.CellReference!.Value!), c => c);
            // Snapshot styles up front: with overlapping ranges a formats paste mutates
            // destination cells that are also sources for later positions.
            var sourceStyles = sourceCells.ToDictionary(pair => pair.Key, pair => pair.Value.StyleIndex?.Value);

            // R17-03: a values copy of a legacy array output is refused when the master cache or the
            // selected cell cache is missing. Snapshot the affected source addresses before the copy
            // mutates anything (overlapping source/destination must read the original snapshot).
            var staleArraySources = pasteMode == "values"
                ? StaleArraySources(sourcePart, sourceBounds)
                : new HashSet<CellRef>();

            // R20-08: a whole-group all/formulas copy transfers the array definition (formula + ref) to
            // the destination without stale caches; a partial group or a multi-cell array transpose is refused up front.
            var destMasters = new Dictionary<CellRef, string>();
            var destOutputs = new HashSet<CellRef>();
            if (pasteMode is "all" or "formulas")
            {
                foreach (var group in ArrayIndex.Build(sourcePart).Intersecting(sourceBounds))
                {
                    if (group.IsDataTable)
                    {
                        throw OfficeMcpException.InvalidData(
                            $"таблица подстановки {group.Range.Address} требует Excel; скопируйте значения или используйте Live-режим");
                    }
                    var covered = sourceBounds.Start.Row <= group.Range.Start.Row && sourceBounds.Start.Column <= group.Range.Start.Column
                        && sourceBounds.End.Row >= group.Range.End.Row && sourceBounds.End.Column >= group.Range.End.Column;
                    if (!covered)
                    {
                        throw OfficeMcpException.InvalidData(
                            $"копирование затрагивает часть массива {group.Range.Address}; скопируйте группу целиком или используйте Live-режим");
                    }

                    if (group.Range.Start == group.Range.End)
                    {
                        var target = Destination(group.Master.Row - sourceBounds.Start.Row,
                            group.Master.Column - sourceBounds.Start.Column);
                        destMasters[target] = target.Address;
                        continue;
                    }

                    if (transpose)
                    {
                        throw OfficeMcpException.InvalidData(
                            $"поворот массива {group.Range.Address} не поддерживается в файловом режиме; используйте Live-режим");
                    }

                    var dr = destStart.Row - sourceBounds.Start.Row;
                    var dc = destStart.Column - sourceBounds.Start.Column;
                    var destRange = new RangeRef(
                        new CellRef(group.Range.Start.Row + dr, group.Range.Start.Column + dc),
                        new CellRef(group.Range.End.Row + dr, group.Range.End.Column + dc));
                    for (var rr = group.Range.Start.Row; rr <= group.Range.End.Row; rr++)
                    {
                        for (var cc = group.Range.Start.Column; cc <= group.Range.End.Column; cc++)
                        {
                            var destPos = new CellRef(rr + dr, cc + dc);
                            if (rr == group.Master.Row && cc == group.Master.Column)
                            {
                                destMasters[destPos] = destRange.Address;
                            }
                            else
                            {
                                destOutputs.Add(destPos);
                            }
                        }
                    }
                }
            }

            CellRef Destination(int row, int column) =>
                new(destStart.Row + (transpose ? column : row), destStart.Column + (transpose ? row : column));

            var dataWritten = false;
            for (var r = 0; r < sourceBounds.RowCount; r++)
            {
                for (var c = 0; c < sourceBounds.ColumnCount; c++)
                {
                    var sourceRef = new CellRef(sourceBounds.Start.Row + r, sourceBounds.Start.Column + c);
                    var destRef = Destination(r, c);
                    sourceCells.TryGetValue(sourceRef, out var src);
                    var srcStyle = sourceStyles.GetValueOrDefault(sourceRef);
                    var destCell = FindCell(destData, destRef);

                    if (pasteMode == "formats")
                    {
                        // Formats-only paste changes the style without rebuilding the content.
                        if (destCell is not null)
                        {
                            destCell.StyleIndex = srcStyle;
                        }
                        else
                        {
                            UpsertCell(destData, destRef, new Cell { CellReference = destRef.Address, StyleIndex = srcStyle });
                        }

                        continue;
                    }

                    if (pasteMode == "values" && staleArraySources.Contains(sourceRef))
                    {
                        throw OfficeMcpException.InvalidData(
                            $"ячейка {sourceRef.Address}: результат массива без сохранённого кеша — вставка values невозможна; пересчитайте книгу");
                    }

                    if (pasteMode == "values" && src?.CellFormula is not null && src.CellValue is null)
                    {
                        throw OfficeMcpException.InvalidData(
                            $"ячейка {sourceRef.Address}: формула без сохранённого результата — вставка values невозможна; пересчитайте книгу или вставьте формулу");
                    }

                    if (pasteMode is "all" or "formulas" && src?.CellFormula is { } formula && string.IsNullOrEmpty(formula.Text))
                    {
                        throw OfficeMcpException.InvalidData(
                            $"ячейка {sourceRef.Address}: формула без собственного текста (участник общей формулы) — файловое копирование не может её разрешить; используйте Live-копирование или скопируйте ведущую ячейку группы");
                    }

                    var style = pasteMode == "all" ? srcStyle : destCell?.StyleIndex?.Value;

                    // R20-08: the group master carries the array formula + translated ref, no cached result;
                    // every other output is cleared so no stale value survives under the new array.
                    if (destMasters.TryGetValue(destRef, out var arrayRef))
                    {
                        var definition = (CellFormula)src!.CellFormula!.CloneNode(true);
                        definition.Reference = arrayRef;
                        var masterCell = new Cell(definition)
                        {
                            CellReference = destRef.Address,
                            CellMetaIndex = src.CellMetaIndex?.Value
                        };
                        if (style is { } ms)
                        {
                            masterCell.StyleIndex = ms;
                        }

                        UpsertCell(destData, destRef, masterCell);
                        dataWritten = true;
                        continue;
                    }

                    if (destOutputs.Contains(destRef))
                    {
                        var outputCell = new Cell { CellReference = destRef.Address };
                        if (style is { } os)
                        {
                            outputCell.StyleIndex = os;
                        }

                        UpsertCell(destData, destRef, outputCell);
                        dataWritten = true;
                        continue;
                    }

                    var srcValue = src is null ? null : ReadValue(src, sharedStrings);
                    var srcFormula = src?.CellFormula is null ? null : "=" + src.CellFormula.Text;
                    object? literalValue = srcValue;
                    if (srcValue is string text)
                    {
                        literalValue = src!.DataType?.Value == CellValues.Error ? new CellErrorText(text) : new LiteralText(text);
                    }

                    var content = pasteMode == "values" ? literalValue : srcFormula ?? literalValue;
                    var newCell = BuildCell(destRef.Address, content);
                    if (style is { } styleValue)
                    {
                        newCell.StyleIndex = styleValue;
                    }

                    UpsertCell(destData, destRef, newCell);
                    dataWritten = true;
                }
            }

            var changes = new WorkbookChanges();
            if (dataWritten)
            {
                changes.AddRange(destSheet ?? sheet, destBounds);
            }

            destPart.Worksheet.Save();
            if (!ReferenceEquals(destPart, sourcePart))
            {
                sourcePart.Worksheet.Save();
            }

            FinishChanges(doc, changes);
            return destBounds.Address;
        });
    }

    /// <summary>CODE_REVIEW_11 R11-01: a shared-formula follower (si without its own text)
    /// needs a master cell defining the group. Reject an edit that orphaned a follower so the
    /// file is never saved corrupted; AtomicFile.Edit discards the temp copy on throw.</summary>
    private static void EnsureSharedFormulasIntact(SpreadsheetDocument doc)
    {
        foreach (var part in doc.WorkbookPart!.WorksheetParts)
        {
            var sheetData = part.Worksheet!.GetFirstChild<SheetData>();
            if (sheetData is null)
            {
                continue;
            }

            var masters = new HashSet<uint>();
            var followers = new List<(string Address, uint Index)>();
            foreach (var cell in sheetData.Elements<Row>().SelectMany(r => r.Elements<Cell>()))
            {
                if (cell.CellFormula is { } formula && formula.SharedIndex is { } index)
                {
                    if (string.IsNullOrEmpty(formula.Text))
                    {
                        followers.Add((cell.CellReference?.Value ?? "?", index.Value));
                    }
                    else
                    {
                        masters.Add(index.Value);
                    }
                }
            }

            foreach (var (address, index) in followers)
            {
                if (!masters.Contains(index))
                {
                    throw OfficeMcpException.InvalidData(
                        $"ячейка {address}: общая формула лишилась ведущей ячейки группы — файловая правка оставит файл повреждённым; отредактируйте группу целиком или используйте Live-режим");
                }
            }
        }
    }

    private static IEnumerable<(string Name, WorksheetPart Part)> EnumerateSheets(SpreadsheetDocument doc, string? sheet)
    {
        var workbookPart = doc.WorkbookPart!;
        if (sheet is not null)
        {
            return [(sheet, GetWorksheetPart(doc, sheet, ""))];
        }

        return GridSheets(workbookPart).Select(x => (x.Sheet.Name!.Value!, x.Part));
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
