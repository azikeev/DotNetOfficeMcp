using System.Text;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeDotNetMCP.Infrastructure.Io;
using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Excel;

/// <summary>
/// File-mode workbook/sheet structure operations (stage 3.2) via Open XML.
/// Rename rewrites sheet references in formulas and names; insert/delete rows/columns
/// shifts cells, merges and column definitions but does NOT rewrite formula references
/// (documented limitation - use live mode for automatic adjustment).
/// </summary>
public sealed partial class OpenXmlWorkbookService
{
    public string[] DeleteSheet(string path, string sheet)
    {
        var full = paths.ValidateExistingFile(path);
        FileLock.EnsureNotLocked(full);

        return AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var workbookPart = doc.WorkbookPart!;
            EnsureWorkbookStructureEditable(workbookPart.Workbook!);
            var sheets = workbookPart.Workbook!.Descendants<Sheet>().ToList();
            var index = FindSheetIndex(sheets, sheet, Path.GetFileName(full));
            var target = sheets[index];
            var remainingSheets = sheets.Where((_, i) => i != index).ToList();
            // Excel refuses to open a workbook without at least one visible sheet; hidden/veryHidden don't count.
            if (!remainingSheets.Any(s => s.State is null || s.State.Value == SheetStateValues.Visible))
            {
                throw OfficeMcpException.InvalidData("в книге должен остаться хотя бы один видимый лист");
            }

            var part = ResolveSheetPart(workbookPart, target);
            var remaining = remainingSheets.Select(s => s.Name!.Value!).ToArray();
            var deletedName = target.Name!.Value!;
            var sheetOrderBeforeDelete = sheets.Select(s => s.Name!.Value!).ToList();
            var deletedTableNames = part is WorksheetPart deletedWorksheet
                ? deletedWorksheet.TableDefinitionParts
                    .Select(tp => tp.Table)
                    .Where(t => t is not null)
                    .SelectMany(t => new[] { t!.Name?.Value, t.DisplayName?.Value })
                    .Where(n => !string.IsNullOrEmpty(n))
                    .Select(n => n!)
                    .ToList()
                : new List<string>();
            CheckVisualSources(workbookPart, deletedName, false, BandContext(workbookPart));
            target.Remove();
            workbookPart.DeletePart(part);
            RemapLocalNames(workbookPart, oldOrder: sheets, newOrder: remainingSheets);
            var seeds = RewriteDeletedSheetRefs(workbookPart, deletedName);
            InvalidateDependentCaches(workbookPart, seeds, sheetOrderBeforeDelete, deletedName, deletedTableNames);
            MarkFullRecalcOnLoad(workbookPart);
            workbookPart.Workbook.Save();
            return remaining;
        });
    }

    /// <summary>Turns direct internal references to a deleted sheet into #REF! across cell
    /// formulas, conditional-formatting/validation formulas, names, tables and charts. A plain
    /// reference that collapses to exactly #REF! gets an error cache so file reads show it
    /// immediately; a compound formula whose result is unknown loses its cache (and shared-formula
    /// followers of a changed master lose theirs) so a values paste is rejected until recalc.
    /// Recreating a sheet with the same name later cannot resurrect the reference. Literals and
    /// external refs survive. Returns the changed cells/names as seeds for transitive cache
    /// invalidation (R14-01).</summary>
    private static StaleSeeds RewriteDeletedSheetRefs(WorkbookPart workbookPart, string deletedName)
    {
        RewriteLinks(workbookPart, deletedName);
        RewriteChartSources(workbookPart, deletedName, "", true);
        var seeds = new StaleSeeds();
        var sheetNames = new Dictionary<WorksheetPart, string>();
        var currentSheets = workbookPart.Workbook!.Descendants<Sheet>().Select(s => s.Name!.Value!).ToList();
        foreach (var (s, part) in GridSheets(workbookPart))
        {
            sheetNames[part] = s.Name!.Value!;
        }

        foreach (var worksheetPart in workbookPart.WorksheetParts)
        {
            var worksheet = worksheetPart.Worksheet!;
            var sheetName = sheetNames[worksheetPart];
            var changed = false;
            var changedShared = new HashSet<uint>();
            foreach (var cell in worksheet.Descendants<Cell>().ToList())
            {
                if (cell.CellFormula is not { } formula)
                {
                    continue;
                }

                var rewritten = RewriteSheetRefs(formula.Text, deletedName, "", deleted: true);
                if (rewritten != formula.Text)
                {
                    formula.Text = rewritten;
                    if (rewritten == "#REF!")
                    {
                        // A plain reference collapses to a known #REF! error.
                        cell.DataType = CellValues.Error;
                        cell.CellValue = new CellValue("#REF!");
                    }
                    else
                    {
                        // Compound formula (IFERROR(...), SUM(#REF!), ...): the real result is
                        // unknown until recalc. Drop the stale cache so a values paste is rejected
                        // instead of freezing a false #REF! constant.
                        cell.CellValue = null;
                        cell.DataType = null;
                    }

                    if (formula.SharedIndex is { } si)
                    {
                        changedShared.Add(si.Value);
                    }

                    if (cell.CellReference?.Value is { } reference)
                    {
                        seeds.Cells.Add((sheetName, reference));
                    }

                    changed = true;
                }
            }

            // Shared-formula followers carry no formula text of their own; when the master of a
            // group changed, their caches are equally stale. Clear them (keep f/si/ref intact).
            if (changedShared.Count > 0)
            {
                foreach (var cell in worksheet.Descendants<Cell>().ToList())
                {
                    if (cell.CellFormula is { } f && f.SharedIndex is { } si &&
                        changedShared.Contains(si.Value) && string.IsNullOrEmpty(f.Text))
                    {
                        cell.CellValue = null;
                        cell.DataType = null;
                        if (cell.CellReference?.Value is { } reference)
                        {
                            seeds.Cells.Add((sheetName, reference));
                        }
                        changed = true;
                    }
                }
            }

            changed |= RewriteFormulas(worksheet.Descendants<Formula>(), deletedName, "", deleted: true);
            changed |= RewriteFormulas(worksheet.Descendants<Formula1>(), deletedName, "", deleted: true);
            changed |= RewriteFormulas(worksheet.Descendants<Formula2>(), deletedName, "", deleted: true);
            if (changed)
            {
                EnsureSheetEditable(worksheetPart);
                worksheet.Save();
            }

            foreach (var tablePart in worksheetPart.TableDefinitionParts)
            {
                if (tablePart.Table is { } table &&
                    RewriteFormulas(table.Descendants<CalculatedColumnFormula>(), deletedName, "", deleted: true))
                {
                    EnsureSheetEditable(worksheetPart);
                    table.Save();
                }
            }

        }

        foreach (var name in workbookPart.Workbook!.Descendants<DefinedName>())
        {
            var rewritten = RewriteSheetRefs(name.Text, deletedName, "", deleted: true);
            if (rewritten != name.Text)
            {
                name.Text = rewritten;
                var scope = name.LocalSheetId is { } id && (int)id.Value < currentSheets.Count
                    ? currentSheets[(int)id.Value]
                    : null;
                seeds.Names.Add(NameKey.Create(scope, name.Name!.Value!));
            }
        }

        return seeds;
    }

    public string RenameSheet(string path, string sheet, string newName)
    {
        RenameSheetWithSheets(path, sheet, newName);
        return newName;
    }

    internal SheetChangeResult RenameSheetWithSheets(string path, string sheet, string newName)
    {
        ValidateSheetName(newName);
        var full = paths.ValidateExistingFile(path);
        FileLock.EnsureNotLocked(full);

        var names = AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var workbookPart = doc.WorkbookPart!;
            EnsureWorkbookStructureEditable(workbookPart.Workbook!);
            var sheets = workbookPart.Workbook!.Descendants<Sheet>().ToList();
            var index = FindSheetIndex(sheets, sheet, Path.GetFileName(full));
            var oldName = sheets[index].Name!.Value!;
            var orderBefore = sheets.Select(s => s.Name!.Value!).ToList();
            if (sheets.Where((s, i) => i != index).Any(s => string.Equals(s.Name, newName, StringComparison.OrdinalIgnoreCase)))
            {
                throw OfficeMcpException.InvalidData($"лист '{newName}' уже существует");
            }

            CheckVisualSources(workbookPart, oldName, false, BandContext(workbookPart));
            RewriteLinks(workbookPart, oldName, newName);
            RewriteChartSources(workbookPart, oldName, newName, false);
            sheets[index].Name = newName;
            foreach (var worksheetPart in workbookPart.WorksheetParts)
            {
                // Cell formulas plus conditional-formatting and data-validation formulas.
                var changed = RewriteFormulas(worksheetPart.Worksheet!.Descendants<CellFormula>(), oldName, newName);
                changed |= RewriteFormulas(worksheetPart.Worksheet.Descendants<Formula>(), oldName, newName);
                changed |= RewriteFormulas(worksheetPart.Worksheet.Descendants<Formula1>(), oldName, newName);
                changed |= RewriteFormulas(worksheetPart.Worksheet.Descendants<Formula2>(), oldName, newName);
                if (changed)
                {
                    EnsureSheetEditable(worksheetPart);
                    worksheetPart.Worksheet.Save();
                }

                foreach (var tablePart in worksheetPart.TableDefinitionParts)
                {
                    if (tablePart.Table is { } table &&
                        RewriteFormulas(table.Descendants<CalculatedColumnFormula>(), oldName, newName))
                    {
                        EnsureSheetEditable(worksheetPart);
                        table.Save();
                    }
                }

            }

            foreach (var name in workbookPart.Workbook.Descendants<DefinedName>())
            {
                name.Text = RewriteSheetRefs(name.Text, oldName, newName);
            }

            // R17-01: re-run the dependency graph so formulas resolving the old name indirectly
            // (INDIRECT over a literal or a cell-built address) and their dependents lose stale caches.
            var changes = new WorkbookChanges
            {
                Structural = true,
                OrderBefore = orderBefore,
                OrderAfter = sheets.Select(s => s.Name!.Value!).ToList(),
            };
            FinishChanges(doc, changes);
            return sheets.Select(s => s.Name!.Value!).ToArray();
        });
        return new SheetChangeResult(full, names);
    }

    public string[] MoveSheet(string path, string sheet, int position)
    {
        var full = paths.ValidateExistingFile(path);
        FileLock.EnsureNotLocked(full);

        return AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var workbookPart = doc.WorkbookPart!;
            EnsureWorkbookStructureEditable(workbookPart.Workbook!);
            var sheetsElement = workbookPart.Workbook!.GetFirstChild<Sheets>()!;
            var sheets = sheetsElement.Elements<Sheet>().ToList();
            var index = FindSheetIndex(sheets, sheet, Path.GetFileName(full));
            if (position < 1 || position > sheets.Count)
            {
                throw OfficeMcpException.InvalidData($"позиция должна быть от 1 до {sheets.Count}");
            }

            if (index != position - 1)
            {
                var oldOrder = sheets.ToList();
                var target = sheets[index];
                sheets.RemoveAt(index);
                sheets.Insert(position - 1, target);
                foreach (var s in sheetsElement.Elements<Sheet>().ToList())
                {
                    s.Remove();
                }

                foreach (var s in sheets)
                {
                    sheetsElement.Append(s);
                }

                RemapLocalNames(workbookPart, oldOrder, sheets);
                InvalidateStructureChangeCaches(workbookPart,
                    oldOrder.Select(s => s.Name!.Value!).ToArray(),
                    sheets.Select(s => s.Name!.Value!).ToArray());
                MarkFullRecalcOnLoad(workbookPart);
            }

            workbookPart.Workbook.Save();
            return sheets.Select(s => s.Name!.Value!).ToArray();
        });
    }

    public string[] CopySheet(string path, string sheet, string newName, int? position = null)
    {
        ValidateSheetName(newName);
        var full = paths.ValidateExistingFile(path);
        FileLock.EnsureNotLocked(full);

        return AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var workbookPart = doc.WorkbookPart!;
            EnsureWorkbookStructureEditable(workbookPart.Workbook!);
            var sheetsElement = workbookPart.Workbook!.GetFirstChild<Sheets>()!;
            var sheets = sheetsElement.Elements<Sheet>().ToList();
            var index = FindSheetIndex(sheets, sheet, Path.GetFileName(full));
            if (sheets.Any(s => string.Equals(s.Name, newName, StringComparison.OrdinalIgnoreCase)))
            {
                throw OfficeMcpException.InvalidData($"лист '{newName}' уже существует");
            }

            if (position is { } p && (p < 1 || p > sheets.Count + 1))
            {
                throw OfficeMcpException.InvalidData($"позиция должна быть от 1 до {sheets.Count + 1}");
            }

            if (ResolveSheetPart(workbookPart, sheets[index]) is not WorksheetPart sourcePart)
            {
                throw OfficeMcpException.InvalidData($"лист '{sheets[index].Name!.Value}' не является рабочим листом (копирование сетки недоступно)");
            }

            var newPart = workbookPart.AddNewPart<WorksheetPart>();
            using (var source = sourcePart.GetStream(FileMode.Open, FileAccess.Read))
            using (var destination = newPart.GetStream(FileMode.Create, FileAccess.Write))
            {
                source.CopyTo(destination);
            }

            var clone = newPart.Worksheet!;
            StripPartReferences(clone);
            clone.Save();

            var copy = new Sheet
            {
                Id = workbookPart.GetIdOfPart(newPart),
                SheetId = sheets.Select(s => s.SheetId?.Value ?? 0).DefaultIfEmpty(0u).Max() + 1,
                Name = newName,
            };

            var insertAt = sheets.Count;
            if (position is { } pos)
            {
                insertAt = pos - 1;
                if (insertAt < sheets.Count)
                {
                    sheetsElement.InsertBefore(copy, sheets[insertAt]);
                }
                else
                {
                    sheetsElement.Append(copy);
                }
            }
            else
            {
                sheetsElement.Append(copy);
            }

            var newOrder = sheets.ToList();
            newOrder.Insert(insertAt, copy);
            RemapLocalNames(workbookPart, oldOrder: sheets, newOrder: newOrder);
            // R17-02: the clone loses the source's local names; rebind-aware seeding drops the
            // caches of clone formulas whose unqualified-name binding changed.
            var changes = new WorkbookChanges
            {
                Structural = true,
                CopySource = sheets[index].Name!.Value!,
                CopyClone = newName,
                OrderBefore = sheets.Select(s => s.Name!.Value!).ToList(),
                OrderAfter = newOrder.Select(s => s.Name!.Value!).ToList(),
            };
            FinishChanges(doc, changes);
            return newOrder.Select(s => s.Name!.Value!).ToArray();
        });
    }

    private const string RelationshipsNamespace =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    /// <summary>R19-02: the clone is copied as an XML stream without the source's relationships, so
    /// every r:id it keeps points at a part that does not exist. Drop the known containers wholesale
    /// (their r:id sits on children), then any element still carrying a relationships attribute at
    /// any depth — extension slices (slicers, timelines) nest theirs inside extLst.</summary>
    private static void StripPartReferences(Worksheet clone)
    {
        foreach (var element in clone.ChildElements.ToList())
        {
            if (element is Hyperlinks or Drawing or LegacyDrawing or LegacyDrawingHeaderFooter
                or DrawingHeaderFooter or Picture or OleObjects or Controls or TableParts or WebPublishItems
                or CustomProperties or CustomSheetViews)
            {
                element.Remove();
            }
        }

        foreach (var element in clone.Descendants().ToList())
        {
            if (element.Parent is not null
                && element.GetAttributes().Any(a => a.NamespaceUri == RelationshipsNamespace))
            {
                element.Remove();
            }
        }
    }

    public string InsertRows(string path, string sheet, int startRow, int count = 1)
    {
        var (start, end) = ValidateBand(startRow, count, CellRef.MaxRow);
        return ShiftBand(path, sheet, rows: true, insert: true, start, count, $"{start}:{end}");
    }

    public string DeleteRows(string path, string sheet, int startRow, int count = 1)
    {
        var (start, end) = ValidateBand(startRow, count, CellRef.MaxRow);
        return ShiftBand(path, sheet, rows: true, insert: false, start, count, $"{start}:{end}");
    }

    public string InsertColumns(string path, string sheet, string startColumn, int count = 1)
    {
        var (start, end) = ValidateBand(CellRef.ParseColumn(startColumn), count, CellRef.MaxColumn);
        return ShiftBand(path, sheet, rows: false, insert: true, start, count,
            $"{CellRef.ColumnName(start)}:{CellRef.ColumnName(end)}");
    }

    public string DeleteColumns(string path, string sheet, string startColumn, int count = 1)
    {
        var (start, end) = ValidateBand(CellRef.ParseColumn(startColumn), count, CellRef.MaxColumn);
        return ShiftBand(path, sheet, rows: false, insert: false, start, count,
            $"{CellRef.ColumnName(start)}:{CellRef.ColumnName(end)}");
    }

    public string MergeCells(string path, string sheet, string range)
    {
        var bounds = RangeRef.Parse(range);
        if (bounds.Start == bounds.End)
        {
            throw OfficeMcpException.InvalidData("объединение требует диапазон минимум из двух ячеек");
        }

        var full = paths.ValidateExistingFile(path);
        FileLock.EnsureNotLocked(full);

        return AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var worksheetPart = GetWorksheetPart(doc, sheet, Path.GetFileName(full));
            EnsureSheetEditable(worksheetPart);
            var worksheet = worksheetPart.Worksheet!;
            var merges = worksheet.GetFirstChild<MergeCells>();
            if (merges is not null && merges.Elements<MergeCell>().Any(m => Overlaps(RangeRef.Parse(m.Reference!), bounds)))
            {
                throw OfficeMcpException.InvalidData("диапазон пересекает существующее объединение ячеек");
            }

            // Merging keeps only the top-left cell. Even a fully covered multi-cell array
            // would leave its master spanning cells that can no longer hold outputs.
            foreach (var group in ArrayIndex.Build(worksheetPart).Intersecting(bounds))
            {
                if (group.IsDataTable || group.Range.Start != bounds.Start || group.Range.End != bounds.Start)
                {
                    throw OfficeMcpException.InvalidData(
                        $"объединение {bounds.Address} затрагивает массив {group.Range.Address}; используйте Live-режим");
                }
            }

            var changes = new WorkbookChanges();
            var sheetData = worksheet.GetFirstChild<SheetData>();
            if (sheetData is not null)
            {
                foreach (var cell in sheetData.Elements<Row>().SelectMany(r => r.Elements<Cell>()).ToList())
                {
                    var reference = CellRef.Parse(cell.CellReference!.Value!);
                    if (Inside(bounds, reference) && reference != bounds.Start)
                    {
                        changes.AddCell(sheet, reference.Address);
                        cell.Remove();
                    }
                }
            }

            merges = EnsureMergeCells(worksheet);
            merges.Append(new MergeCell { Reference = bounds.Address });
            merges.Count = (uint)merges.ChildElements.Count;
            worksheet.Save();
            FinishChanges(doc, changes);
            return bounds.Address;
        });
    }

    public string[] UnmergeCells(string path, string sheet, string range)
    {
        var bounds = RangeRef.Parse(range);
        var full = paths.ValidateExistingFile(path);
        FileLock.EnsureNotLocked(full);

        return AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var worksheetPart = GetWorksheetPart(doc, sheet, Path.GetFileName(full));
            EnsureSheetEditable(worksheetPart);
            var worksheet = worksheetPart.Worksheet!;
            var merges = worksheet.GetFirstChild<MergeCells>();
            var removed = new List<string>();
            if (merges is not null)
            {
                foreach (var merge in merges.Elements<MergeCell>().ToList())
                {
                    if (Overlaps(RangeRef.Parse(merge.Reference!), bounds))
                    {
                        removed.Add(merge.Reference!);
                        merge.Remove();
                    }
                }

                if (merges.HasChildren)
                {
                    merges.Count = (uint)merges.ChildElements.Count;
                }
                else
                {
                    merges.Remove();
                }

                worksheet.Save();
            }

            return removed.ToArray();
        });
    }

    internal static void ValidateRowSettings(double? height, bool? hidden)
    {
        if (height is null && hidden is null)
        {
            throw OfficeMcpException.InvalidData("укажите height и/или hidden");
        }

        if (height is { } h && !(h > 0 && h <= 409))
        {
            throw OfficeMcpException.InvalidData("высота строки должна быть больше 0 и не более 409 пунктов");
        }
    }

    public string SetRows(string path, string sheet, int startRow, int count = 1, double? height = null, bool? hidden = null)
    {
        var (start, end) = ValidateBand(startRow, count, CellRef.MaxRow);
        ValidateRowSettings(height, hidden);

        var full = paths.ValidateExistingFile(path);
        FileLock.EnsureNotLocked(full);

        return AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var worksheetPart = GetWorksheetPart(doc, sheet, Path.GetFileName(full));
            EnsureSheetEditable(worksheetPart);
            var worksheet = worksheetPart.Worksheet!;
            var sheetData = worksheet.GetFirstChild<SheetData>() ?? worksheet.AppendChild(new SheetData());

            for (var r = start; r <= end; r++)
            {
                var rowIndex = (uint)r;
                var row = sheetData.Elements<Row>().FirstOrDefault(x => x.RowIndex?.Value == rowIndex);
                if (row is null)
                {
                    row = new Row { RowIndex = rowIndex };
                    var next = sheetData.Elements<Row>().FirstOrDefault(x => x.RowIndex?.Value > rowIndex);
                    if (next is null)
                    {
                        sheetData.Append(row);
                    }
                    else
                    {
                        sheetData.InsertBefore(row, next);
                    }
                }

                if (height is { } h)
                {
                    row.Height = h;
                    row.CustomHeight = true;
                }

                if (hidden is { } hide)
                {
                    row.Hidden = hide ? true : null;
                }
            }

            worksheet.Save();
            return $"{start}:{end}";
        });
    }

    public string SetColumns(string path, string sheet, string startColumn, int count = 1, double? width = null, bool? hidden = null)
    {
        var (start, end) = ValidateBand(CellRef.ParseColumn(startColumn), count, CellRef.MaxColumn);
        if (width is null && hidden is null)
        {
            throw OfficeMcpException.InvalidData("укажите width и/или hidden");
        }

        if (width is not null and (< 0 or > 255))
        {
            throw OfficeMcpException.InvalidData("ширина столбца должна быть от 0 до 255 символов");
        }

        var full = paths.ValidateExistingFile(path);
        FileLock.EnsureNotLocked(full);

        return AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var worksheetPart = GetWorksheetPart(doc, sheet, Path.GetFileName(full));
            EnsureSheetEditable(worksheetPart);
            var worksheet = worksheetPart.Worksheet!;
            var columns = worksheet.GetFirstChild<Columns>();
            if (columns is null)
            {
                columns = new Columns();
                var sheetData = worksheet.GetFirstChild<SheetData>() ?? worksheet.AppendChild(new SheetData());
                worksheet.InsertBefore(columns, sheetData);
            }

            // Split existing definitions around the target band. The pieces inside the band keep the
            // properties (width, style, outline, ...) of the definition they came from; only the requested
            // width/hidden are overridden, so hiding a column never discards its width or style.
            var pieces = new List<Column>();
            var band = new List<Column>();
            foreach (var column in columns.Elements<Column>().ToList())
            {
                int min = (int)column.Min!.Value, max = (int)column.Max!.Value;
                if (max < start || min > end)
                {
                    pieces.Add((Column)column.CloneNode(true));
                    continue;
                }

                if (min < start)
                {
                    var left = (Column)column.CloneNode(true);
                    left.Max = (uint)(start - 1);
                    pieces.Add(left);
                }

                if (max > end)
                {
                    var right = (Column)column.CloneNode(true);
                    right.Min = (uint)(end + 1);
                    pieces.Add(right);
                }

                var middle = (Column)column.CloneNode(true);
                middle.Min = (uint)Math.Max(min, start);
                middle.Max = (uint)Math.Min(max, end);
                band.Add(middle);
            }

            // Fill any gaps inside the band that no existing definition covered.
            band.Sort((a, b) => a.Min!.Value.CompareTo(b.Min!.Value));
            var cursor = start;
            foreach (var piece in band)
            {
                if ((int)piece.Min!.Value > cursor)
                {
                    pieces.Add(new Column { Min = (uint)cursor, Max = (uint)(piece.Min.Value - 1) });
                }

                if (width is { } w)
                {
                    piece.Width = w;
                    piece.CustomWidth = true;
                }

                if (hidden is { } hide)
                {
                    piece.Hidden = hide ? true : null;
                }

                pieces.Add(piece);
                cursor = (int)piece.Max!.Value + 1;
            }

            if (cursor <= end)
            {
                var tail = new Column { Min = (uint)cursor, Max = (uint)end };
                if (width is { } w)
                {
                    tail.Width = w;
                    tail.CustomWidth = true;
                }

                if (hidden is { } hide)
                {
                    tail.Hidden = hide ? true : null;
                }

                pieces.Add(tail);
            }

            columns.RemoveAllChildren();
            foreach (var piece in pieces.OrderBy(c => c.Min!.Value))
            {
                columns.Append(piece);
            }

            worksheet.Save();
            return $"{CellRef.ColumnName(start)}:{CellRef.ColumnName(end)}";
        });
    }

    public SheetVisibilityResult SetSheetVisibility(string path, string sheet, bool visible)
    {
        var full = paths.ValidateExistingFile(path);
        FileLock.EnsureNotLocked(full);

        return AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var workbookPart = doc.WorkbookPart!;
            EnsureWorkbookStructureEditable(workbookPart.Workbook!);
            var sheets = workbookPart.Workbook!.Descendants<Sheet>().ToList();
            var index = FindSheetIndex(sheets, sheet, Path.GetFileName(full));
            var target = sheets[index];
            if (!visible)
            {
                var visibleCount = sheets.Count(s => (s.State?.Value ?? SheetStateValues.Visible) == SheetStateValues.Visible);
                if (visibleCount <= 1 && (target.State?.Value ?? SheetStateValues.Visible) == SheetStateValues.Visible)
                {
                    throw OfficeMcpException.InvalidData("нельзя скрыть последний видимый лист книги");
                }

                target.State = SheetStateValues.Hidden;
            }
            else
            {
                target.State = null;
            }

            workbookPart.Workbook.Save();
            return new SheetVisibilityResult(sheet, visible);
        });
    }

    private static (int Start, int End) ValidateBand(int start, int count, int max) =>
        ExcelRangeLimits.Band(start, count, max);

    private static int FindSheetIndex(List<Sheet> sheets, string name, string workbookLabel)
    {
        var index = sheets.FindIndex(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase));
        return index < 0 ? throw OfficeMcpException.SheetNotFound(name, workbookLabel) : index;
    }

    /// <summary>
    /// Sheet-scoped defined names store the sheet INDEX; after delete/move/copy the
    /// indexes change, so remap (or drop names of deleted sheets).
    /// </summary>
    private static void RemapLocalNames(WorkbookPart workbookPart, List<Sheet> oldOrder, List<Sheet> newOrder)
    {
        var names = workbookPart.Workbook!.GetFirstChild<DefinedNames>();
        if (names is null)
        {
            return;
        }

        foreach (var name in names.Elements<DefinedName>().ToList())
        {
            if (name.LocalSheetId is null)
            {
                continue;
            }

            var oldIndex = (int)name.LocalSheetId.Value;
            if (oldIndex >= oldOrder.Count)
            {
                name.Remove();
                continue;
            }

            var newIndex = newOrder.IndexOf(oldOrder[oldIndex]);
            if (newIndex < 0)
            {
                name.Remove();
            }
            else
            {
                name.LocalSheetId = (uint)newIndex;
            }
        }

        if (!names.HasChildren)
        {
            names.Remove();
        }
    }

    private string ShiftBand(string path, string sheet, bool rows, bool insert, int start, int count, string result)
    {
        var full = paths.ValidateExistingFile(path);
        FileLock.EnsureNotLocked(full);

        return AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var worksheetPart = GetWorksheetPart(doc, sheet, Path.GetFileName(full));
            EnsureSheetEditable(worksheetPart);
            var worksheet = worksheetPart.Worksheet!;
            var sheetData = worksheet.GetFirstChild<SheetData>();

            // R20-07: the sheet-limit check lives in CheckBandEdit so every entry point shares it.
            var changes = new WorkbookChanges { Structural = true };
            var sortEdits = CheckBandEdit(worksheetPart, changes, rows, insert, start, count);
            // R20-04: snapshot the shifted band before mutation so dependent caches are cleared.
            var band = AffectedBand(worksheetPart, rows, start, count, insert);

            ShiftCells(sheetData, rows, insert, start, count);
            ShiftMerges(worksheet, rows, insert, start, count);
            if (!rows)
            {
                ShiftColumnDefinitions(worksheet, insert, start, count);
            }

            ApplyBandEdit(worksheetPart, sortEdits, rows, insert, start, count);

            worksheet.Save();
            if (band is { } affected)
            {
                changes.AddRange(sheet, affected);
            }

            FinishChanges(doc, changes);
            return result;
        });
    }

    private static void ShiftCells(SheetData? sheetData, bool rows, bool insert, int start, int count)
    {
        if (sheetData is null)
        {
            return;
        }

        var end = start + count - 1;
        foreach (var row in sheetData.Elements<Row>().ToList())
        {
            var rowIndex = (int)(row.RowIndex?.Value ?? 0);
            if (rows)
            {
                if (!insert && rowIndex >= start && rowIndex <= end)
                {
                    row.Remove();
                    continue;
                }

                var shift = insert ? (rowIndex >= start ? count : 0) : (rowIndex > end ? -count : 0);
                if (shift == 0)
                {
                    continue;
                }

                row.RowIndex = (uint)(rowIndex + shift);
                foreach (var cell in row.Elements<Cell>())
                {
                    var reference = CellRef.Parse(cell.CellReference!.Value!);
                    cell.CellReference = new CellRef(reference.Row + shift, reference.Column).Address;
                }
            }
            else
            {
                foreach (var cell in row.Elements<Cell>().ToList())
                {
                    var reference = CellRef.Parse(cell.CellReference!.Value!);
                    if (!insert && reference.Column >= start && reference.Column <= end)
                    {
                        cell.Remove();
                        continue;
                    }

                    var shift = insert ? (reference.Column >= start ? count : 0) : (reference.Column > end ? -count : 0);
                    if (shift != 0)
                    {
                        cell.CellReference = new CellRef(reference.Row, reference.Column + shift).Address;
                    }
                }
            }
        }
    }

    private static void ShiftMerges(Worksheet worksheet, bool rows, bool insert, int start, int count)
    {
        var merges = worksheet.GetFirstChild<MergeCells>();
        if (merges is null)
        {
            return;
        }

        var end = start + count - 1;
        foreach (var merge in merges.Elements<MergeCell>().ToList())
        {
            var bounds = RangeRef.Parse(merge.Reference!);
            int s = rows ? bounds.Start.Row : bounds.Start.Column;
            int e = rows ? bounds.End.Row : bounds.End.Column;
            int newStart, newEnd;
            if (insert)
            {
                newStart = s >= start ? s + count : s;
                newEnd = e >= start ? e + count : e;
            }
            else
            {
                newStart = s < start ? s : s > end ? s - count : start;
                newEnd = e < start ? e : e > end ? e - count : start - 1;
            }

            if (newEnd <= newStart)
            {
                merge.Remove();
                continue;
            }

            merge.Reference = rows
                ? new RangeRef(new CellRef(newStart, bounds.Start.Column), new CellRef(newEnd, bounds.End.Column)).Address
                : new RangeRef(new CellRef(bounds.Start.Row, newStart), new CellRef(bounds.End.Row, newEnd)).Address;
        }

        if (merges.HasChildren)
        {
            merges.Count = (uint)merges.ChildElements.Count;
        }
        else
        {
            merges.Remove();
        }
    }

    private static void ShiftColumnDefinitions(Worksheet worksheet, bool insert, int start, int count)
    {
        var columns = worksheet.GetFirstChild<Columns>();
        if (columns is null)
        {
            return;
        }

        var end = start + count - 1;
        foreach (var column in columns.Elements<Column>().ToList())
        {
            int min = (int)column.Min!.Value, max = (int)column.Max!.Value;
            int newMin, newMax;
            if (insert)
            {
                newMin = min >= start ? min + count : min;
                newMax = max >= start ? max + count : max;
            }
            else
            {
                newMin = min < start ? min : min > end ? min - count : start;
                newMax = max < start ? max : max > end ? max - count : start - 1;
            }

            if (newMax < newMin)
            {
                column.Remove();
                continue;
            }

            column.Min = (uint)newMin;
            column.Max = (uint)newMax;
        }

        if (!columns.HasChildren)
        {
            columns.Remove();
        }
    }

    private static bool Overlaps(RangeRef a, RangeRef b) =>
        a.Start.Row <= b.End.Row && b.Start.Row <= a.End.Row &&
        a.Start.Column <= b.End.Column && b.Start.Column <= a.End.Column;

    private static bool Inside(RangeRef bounds, CellRef cell) =>
        cell.Row >= bounds.Start.Row && cell.Row <= bounds.End.Row &&
        cell.Column >= bounds.Start.Column && cell.Column <= bounds.End.Column;

    /// <summary>Creates/locates the mergeCells element at its schema position (after sheetData/autoFilter, before phoneticPr).</summary>
    private static MergeCells EnsureMergeCells(Worksheet worksheet)
    {
        var existing = worksheet.GetFirstChild<MergeCells>();
        if (existing is not null)
        {
            return existing;
        }

        OpenXmlElement? anchor = null;
        foreach (var child in worksheet.ChildElements)
        {
            if (child is SheetProperties or SheetDimension or SheetViews or SheetFormatProperties
                or Columns or SheetData or SheetCalculationProperties or SheetProtection
                or ProtectedRanges or Scenarios or AutoFilter or SortState or DataConsolidate or CustomSheetViews)
            {
                anchor = child;
            }
        }

        var merges = new MergeCells();
        if (anchor is null)
        {
            worksheet.InsertAt(merges, 0);
        }
        else
        {
            worksheet.InsertAfter(merges, anchor);
        }

        return merges;
    }

    private static readonly Regex SimpleSheetName = new(@"^[A-Za-z_][A-Za-z0-9_.]*$", RegexOptions.Compiled);

    private static string QuoteSheetName(string name) =>
        SimpleSheetName.IsMatch(name) && !CellRef.TryParse(name, out _)
            ? name
            : "'" + name.Replace("'", "''") + "'";

    private static bool RewriteFormulas(IEnumerable<OpenXmlLeafTextElement> formulas, string oldName, string newName, bool deleted = false)
    {
        var changed = false;
        foreach (var formula in formulas)
        {
            var rewritten = RewriteSheetRefs(formula.Text, oldName, newName, deleted);
            if (rewritten != formula.Text)
            {
                formula.Text = rewritten;
                changed = true;
            }
        }
        return changed;
    }

    /// <summary>
    /// Rewrites sheet references OldName! / 'Old Name'! to the new sheet name, including both
    /// boundaries of 3D ranges (Jan:Mar!A1, 'Jan Feb':'Mar Apr'!A1, 'Jan Feb:Mar Apr'!A1).
    /// String literals, external-book references and unrelated tokens are copied verbatim.
    /// When <paramref name="deleted"/> is true, matching references collapse to #REF! instead.
    /// </summary>
    private static string RewriteSheetRefs(string text, string oldName, string newName, bool deleted = false)
    {
        if (string.IsNullOrEmpty(text) ||
            (!text.Contains(oldName, StringComparison.OrdinalIgnoreCase) &&
             !text.Contains(oldName.Replace("'", "''"), StringComparison.OrdinalIgnoreCase)))
        {
            return text;
        }

        bool Matches(string name) => string.Equals(name, oldName, StringComparison.OrdinalIgnoreCase);

        var result = new StringBuilder(text.Length);
        var i = 0;
        while (i < text.Length)
        {
            var ch = text[i];
            if (ch == '"')
            {
                // String literal: copy verbatim ("" is an escaped quote).
                var j = i + 1;
                while (j < text.Length)
                {
                    if (text[j] == '"')
                    {
                        if (j + 1 < text.Length && text[j + 1] == '"')
                        {
                            j += 2;
                            continue;
                        }

                        break;
                    }

                    j++;
                }

                result.Append(text, i, Math.Min(j, text.Length - 1) - i + 1);
                i = j + 1;
                continue;
            }

            if (ch == '[')
            {
                // A bracketed region is either an external-book prefix ([1]Jan!A1) or a structured
                // table reference (Sales[[Data!A1]]). Copy it verbatim: a column name inside the
                // brackets is not a sheet reference. Track nesting and apostrophe escapes (']' is
                // an escaped ']' inside a column name). The external-book sheet name that follows
                // a '[...]' prefix is still protected by the ']' guard below.
                var depth = 0;
                var j = i;
                while (j < text.Length)
                {
                    var c = text[j];
                    if (c == '\'')
                    {
                        j += 2;
                        continue;
                    }

                    if (c == '[')
                    {
                        depth++;
                    }
                    else if (c == ']' && --depth == 0)
                    {
                        j++;
                        break;
                    }

                    j++;
                }

                if (depth != 0)
                {
                    throw OfficeMcpException.InvalidData($"незакрытая скобочная ссылка в формуле: {text}");
                }

                result.Append(text, i, j - i);
                i = j;
                continue;
            }

            if (ch == '\'' || char.IsLetterOrDigit(ch) || ch is '_' or '.' or '$')
            {
                // ']' right before the reference means an external-book prefix ([1]Jan:Mar!A1);
                // '[' inside a quoted name means the same ('[1]Jan'!A1) - never rewrite those.
                var externalRef = i > 0 && text[i - 1] == ']';
                var pos = i;
                if (!TryReadSheetName(text, ref pos, out var first))
                {
                    result.Append(ch);
                    i++;
                    continue;
                }

                var firstEnd = pos;
                string? second = null;
                var secondStart = pos;
                var secondEnd = pos;
                if (pos < text.Length && text[pos] == ':')
                {
                    var p2 = pos + 1;
                    secondStart = p2;
                    if (TryReadSheetName(text, ref p2, out var secondName))
                    {
                        second = secondName;
                        secondEnd = p2;
                        pos = p2;
                    }
                }

                if (pos >= text.Length || text[pos] != '!')
                {
                    // Not a sheet reference (plain token, cell range, ...): keep the name verbatim.
                    result.Append(text, i, firstEnd - i);
                    i = firstEnd;
                    continue;
                }

                if (externalRef || first.Contains('['))
                {
                    result.Append(text, i, pos + 1 - i);
                    i = pos + 1;
                    continue;
                }

                if (second is null && first.Contains(':'))
                {
                    // Combined quoted 3D form 'Jan Feb:Mar Apr'! (sheet names cannot contain ':').
                    var parts = first.Split(':', 2);
                    if (Matches(parts[0]) || Matches(parts[1]))
                    {
                        if (deleted)
                        {
                            result.Append("#REF!");
                            i = SkipCellReference(text, pos + 1);
                            continue;
                        }

                        result.Append('\'')
                            .Append((Matches(parts[0]) ? newName : parts[0]).Replace("'", "''"))
                            .Append(':')
                            .Append((Matches(parts[1]) ? newName : parts[1]).Replace("'", "''"))
                            .Append("'!");
                    }
                    else
                    {
                        result.Append(text, i, pos + 1 - i);
                    }

                    i = pos + 1;
                    continue;
                }

                if (Matches(first) || (second is not null && Matches(second)))
                {
                    if (deleted)
                    {
                        result.Append("#REF!");
                        i = SkipCellReference(text, pos + 1);
                        continue;
                    }

                    result.Append(Matches(first) ? QuoteSheetName(newName) : text[i..firstEnd]);
                    if (second is not null)
                    {
                        result.Append(':')
                            .Append(Matches(second) ? QuoteSheetName(newName) : text[secondStart..secondEnd]);
                    }

                    result.Append('!');
                }
                else
                {
                    result.Append(text, i, pos + 1 - i);
                }

                i = pos + 1;
                continue;
            }

            result.Append(ch);
            i++;
        }

        return result.ToString();
    }

    /// <summary>Skips the cell/range/name token that follows a sheet separator (A1, $A$1,
    /// A1:B2, MyName) so a deleted-sheet reference collapses to a single #REF! — Excel rejects
    /// a leftover '#REF!A1'.</summary>
    private static int SkipCellReference(string text, int start)
    {
        var k = start;
        while (k < text.Length && (char.IsLetterOrDigit(text[k]) || text[k] is '$' or ':' or '.' or '_'))
        {
            k++;
        }

        return k;
    }

    /// <summary>
    /// Reads a quoted ('' escapes) or bare sheet name at pos; advances pos past it on success.
    /// </summary>
    private static bool TryReadSheetName(string text, ref int pos, out string name)
    {
        name = "";
        if (pos >= text.Length)
        {
            return false;
        }

        if (text[pos] == '\'')
        {
            var sb = new StringBuilder();
            var j = pos + 1;
            while (j < text.Length)
            {
                if (text[j] == '\'')
                {
                    if (j + 1 < text.Length && text[j + 1] == '\'')
                    {
                        sb.Append('\'');
                        j += 2;
                        continue;
                    }

                    break;
                }

                sb.Append(text[j]);
                j++;
            }

            if (j >= text.Length || text[j] != '\'')
            {
                return false;
            }

            name = sb.ToString();
            pos = j + 1;
            return true;
        }

        var start = pos;
        while (pos < text.Length && (char.IsLetterOrDigit(text[pos]) || text[pos] is '_' or '.' or '$'))
        {
            pos++;
        }

        if (pos == start)
        {
            return false;
        }

        name = text[start..pos];
        return true;
    }
}
