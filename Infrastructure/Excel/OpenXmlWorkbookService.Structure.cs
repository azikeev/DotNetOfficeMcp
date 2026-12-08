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

        using var doc = OpenWrite(full);
        var workbookPart = doc.WorkbookPart!;
        var sheets = workbookPart.Workbook!.Descendants<Sheet>().ToList();
        var index = FindSheetIndex(sheets, sheet, Path.GetFileName(full));
        if (sheets.Count == 1)
        {
            throw OfficeMcpException.InvalidData("в книге должен остаться хотя бы один лист");
        }

        var target = sheets[index];
        var part = (WorksheetPart)workbookPart.GetPartById(target.Id!);
        var remaining = sheets.Where((_, i) => i != index).Select(s => s.Name!.Value!).ToArray();
        target.Remove();
        workbookPart.DeletePart(part);
        RemapLocalNames(workbookPart, oldOrder: sheets, newOrder: sheets.Where((_, i) => i != index).ToList());
        workbookPart.Workbook.Save();
        return remaining;
    }

    public string RenameSheet(string path, string sheet, string newName)
    {
        ValidateSheetName(newName);
        var full = paths.ValidateExistingFile(path);
        FileLock.EnsureNotLocked(full);

        using var doc = OpenWrite(full);
        var workbookPart = doc.WorkbookPart!;
        var sheets = workbookPart.Workbook!.Descendants<Sheet>().ToList();
        var index = FindSheetIndex(sheets, sheet, Path.GetFileName(full));
        var oldName = sheets[index].Name!.Value!;
        if (sheets.Where((s, i) => i != index).Any(s => string.Equals(s.Name, newName, StringComparison.OrdinalIgnoreCase)))
        {
            throw OfficeMcpException.InvalidData($"лист '{newName}' уже существует");
        }

        sheets[index].Name = newName;
        foreach (var worksheetPart in workbookPart.WorksheetParts)
        {
            var changed = false;
            foreach (var formula in worksheetPart.Worksheet!.Descendants<CellFormula>())
            {
                var rewritten = RewriteSheetRefs(formula.Text, oldName, newName);
                if (rewritten != formula.Text)
                {
                    formula.Text = rewritten;
                    changed = true;
                }
            }

            if (changed)
            {
                worksheetPart.Worksheet.Save();
            }
        }

        foreach (var name in workbookPart.Workbook.Descendants<DefinedName>())
        {
            name.Text = RewriteSheetRefs(name.Text, oldName, newName);
        }

        MarkFullRecalcOnLoad(workbookPart);
        workbookPart.Workbook.Save();
        return newName;
    }

    public string[] MoveSheet(string path, string sheet, int position)
    {
        var full = paths.ValidateExistingFile(path);
        FileLock.EnsureNotLocked(full);

        using var doc = OpenWrite(full);
        var workbookPart = doc.WorkbookPart!;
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
        }

        workbookPart.Workbook.Save();
        return sheets.Select(s => s.Name!.Value!).ToArray();
    }

    public string[] CopySheet(string path, string sheet, string newName, int? position = null)
    {
        ValidateSheetName(newName);
        var full = paths.ValidateExistingFile(path);
        FileLock.EnsureNotLocked(full);

        using var doc = OpenWrite(full);
        var workbookPart = doc.WorkbookPart!;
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

        var sourcePart = (WorksheetPart)workbookPart.GetPartById(sheets[index].Id!);
        var newPart = workbookPart.AddNewPart<WorksheetPart>();
        using (var source = sourcePart.GetStream(FileMode.Open, FileAccess.Read))
        using (var destination = newPart.GetStream(FileMode.Create, FileAccess.Write))
        {
            source.CopyTo(destination);
        }

        // The cloned XML keeps r:id references to parts (drawings, hyperlinks, tables)
        // that are not copied; strip those elements so the clone stays a valid package.
        var clone = newPart.Worksheet!;
        foreach (var element in clone.ChildElements.ToList())
        {
            if (element is Hyperlinks or Drawing or LegacyDrawing or LegacyDrawingHeaderFooter
                or Picture or OleObjects or Controls or TableParts or WebPublishItems)
            {
                element.Remove();
            }
        }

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
        workbookPart.Workbook.Save();
        return newOrder.Select(s => s.Name!.Value!).ToArray();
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

        using var doc = OpenWrite(full);
        var worksheetPart = GetWorksheetPart(doc, sheet, Path.GetFileName(full));
        var worksheet = worksheetPart.Worksheet!;
        var merges = worksheet.GetFirstChild<MergeCells>();
        if (merges is not null && merges.Elements<MergeCell>().Any(m => Overlaps(RangeRef.Parse(m.Reference!), bounds)))
        {
            throw OfficeMcpException.InvalidData("диапазон пересекает существующее объединение ячеек");
        }

        // Excel keeps only the top-left value of a merged range.
        var sheetData = worksheet.GetFirstChild<SheetData>();
        if (sheetData is not null)
        {
            foreach (var cell in sheetData.Elements<Row>().SelectMany(r => r.Elements<Cell>()).ToList())
            {
                var reference = CellRef.Parse(cell.CellReference!.Value!);
                if (Inside(bounds, reference) && reference != bounds.Start)
                {
                    cell.Remove();
                }
            }
        }

        merges = EnsureMergeCells(worksheet);
        merges.Append(new MergeCell { Reference = bounds.Address });
        merges.Count = (uint)merges.ChildElements.Count;
        worksheet.Save();
        return bounds.Address;
    }

    public string[] UnmergeCells(string path, string sheet, string range)
    {
        var bounds = RangeRef.Parse(range);
        var full = paths.ValidateExistingFile(path);
        FileLock.EnsureNotLocked(full);

        using var doc = OpenWrite(full);
        var worksheetPart = GetWorksheetPart(doc, sheet, Path.GetFileName(full));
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
    }

    public string SetRows(string path, string sheet, int startRow, int count = 1, double? height = null, bool? hidden = null)
    {
        var (start, end) = ValidateBand(startRow, count, CellRef.MaxRow);
        if (height is null && hidden is null)
        {
            throw OfficeMcpException.InvalidData("укажите height и/или hidden");
        }

        if (height is not null and (<= 0 or > 409))
        {
            throw OfficeMcpException.InvalidData("высота строки должна быть от 0 до 409 пунктов");
        }

        var full = paths.ValidateExistingFile(path);
        FileLock.EnsureNotLocked(full);

        using var doc = OpenWrite(full);
        var worksheetPart = GetWorksheetPart(doc, sheet, Path.GetFileName(full));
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

        using var doc = OpenWrite(full);
        var worksheetPart = GetWorksheetPart(doc, sheet, Path.GetFileName(full));
        var worksheet = worksheetPart.Worksheet!;
        var columns = worksheet.GetFirstChild<Columns>();
        if (columns is null)
        {
            columns = new Columns();
            var sheetData = worksheet.GetFirstChild<SheetData>() ?? worksheet.AppendChild(new SheetData());
            worksheet.InsertBefore(columns, sheetData);
        }

        // Split existing definitions around the target band, then apply the new settings.
        var pieces = new List<Column>();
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
        }

        var target = new Column { Min = (uint)start, Max = (uint)end };
        if (width is { } w)
        {
            target.Width = w;
            target.CustomWidth = true;
        }

        if (hidden is { } hide)
        {
            target.Hidden = hide ? true : null;
        }

        pieces.Add(target);
        columns.RemoveAllChildren();
        foreach (var piece in pieces.OrderBy(c => c.Min!.Value))
        {
            columns.Append(piece);
        }

        worksheet.Save();
        return $"{CellRef.ColumnName(start)}:{CellRef.ColumnName(end)}";
    }

    public SheetVisibilityResult SetSheetVisibility(string path, string sheet, bool visible)
    {
        var full = paths.ValidateExistingFile(path);
        FileLock.EnsureNotLocked(full);

        using var doc = OpenWrite(full);
        var workbookPart = doc.WorkbookPart!;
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
    }

    private static (int Start, int End) ValidateBand(int start, int count, int max)
    {
        if (start < 1 || count < 1 || start + count - 1 > max)
        {
            throw OfficeMcpException.InvalidData($"диапазон структурной операции выходит за пределы листа (start={start}, count={count})");
        }

        return (start, start + count - 1);
    }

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

        using var doc = OpenWrite(full);
        var worksheetPart = GetWorksheetPart(doc, sheet, Path.GetFileName(full));
        var worksheet = worksheetPart.Worksheet!;
        var sheetData = worksheet.GetFirstChild<SheetData>();

        if (insert && sheetData is not null)
        {
            var used = ComputeUsedRange(sheetData);
            var maxUsed = rows ? used?.End.Row ?? 0 : used?.End.Column ?? 0;
            var limit = rows ? CellRef.MaxRow : CellRef.MaxColumn;
            if (maxUsed + count > limit)
            {
                throw OfficeMcpException.InvalidData("вставка выходит за пределы листа Excel");
            }
        }

        ShiftCells(sheetData, rows, insert, start, count);
        ShiftMerges(worksheet, rows, insert, start, count);
        if (!rows)
        {
            ShiftColumnDefinitions(worksheet, insert, start, count);
        }

        MarkFullRecalcOnLoad(doc.WorkbookPart!);
        doc.WorkbookPart!.Workbook!.Save();
        worksheet.Save();
        return result;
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

    /// <summary>
    /// Rewrites 'OldName!' / OldName! tokens (outside string literals and quoted names)
    /// to the new sheet name; quoted names with embedded '' escapes are handled.
    /// </summary>
    private static string RewriteSheetRefs(string text, string oldName, string newName)
    {
        if (string.IsNullOrEmpty(text) ||
            (!text.Contains(oldName, StringComparison.OrdinalIgnoreCase) &&
             !text.Contains(oldName.Replace("'", "''"), StringComparison.OrdinalIgnoreCase)))
        {
            return text;
        }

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

            if (ch == '\'')
            {
                var j = i + 1;
                var name = new StringBuilder();
                while (j < text.Length)
                {
                    if (text[j] == '\'')
                    {
                        if (j + 1 < text.Length && text[j + 1] == '\'')
                        {
                            name.Append('\'');
                            j += 2;
                            continue;
                        }

                        break;
                    }

                    name.Append(text[j]);
                    j++;
                }

                if (j + 1 < text.Length && text[j] == '\'' && text[j + 1] == '!' &&
                    string.Equals(name.ToString(), oldName, StringComparison.OrdinalIgnoreCase))
                {
                    result.Append(QuoteSheetName(newName)).Append('!');
                    i = j + 2;
                }
                else
                {
                    result.Append(text, i, Math.Min(j, text.Length - 1) - i + 1);
                    i = j < text.Length ? j + 1 : text.Length;
                }

                continue;
            }

            if (char.IsLetterOrDigit(ch) || ch is '_' or '.' or '$')
            {
                var j = i;
                while (j < text.Length && (char.IsLetterOrDigit(text[j]) || text[j] is '_' or '.' or '$'))
                {
                    j++;
                }

                var token = text[i..j];
                if (j < text.Length && text[j] == '!' && string.Equals(token, oldName, StringComparison.OrdinalIgnoreCase))
                {
                    result.Append(QuoteSheetName(newName)).Append('!');
                    i = j + 1;
                }
                else
                {
                    result.Append(token);
                    i = j;
                }

                continue;
            }

            result.Append(ch);
            i++;
        }

        return result.ToString();
    }
}