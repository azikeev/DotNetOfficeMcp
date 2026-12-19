using System.Runtime.InteropServices;
using OfficeDotNetMCP.Infrastructure.Com;
using ExcelRange = Microsoft.Office.Interop.Excel.Range;
using ExcelWorksheet = Microsoft.Office.Interop.Excel.Worksheet;
using Microsoft.Office.Interop.Excel;

namespace OfficeDotNetMCP.Infrastructure.Excel;

public sealed partial class ExcelLiveService
{
    private Task<ExcelPage<T>> ReadSpecialPage<T>(string workbook, string? sheet, long startIndex,
        int maxResults, bool errors, Func<string, string, ExcelRange, T> read, CancellationToken token)
    {
        var result = new PageBuilder<T>(startIndex, maxResults);
        return com.InvokeAsync(() =>
        {
            var book = AcquireWorkbook(workbook);
            List<ExcelWorksheet>? sheets = null;
            try
            {
                sheets = GetWorksheets(book, sheet);
                foreach (var ws in sheets)
                {
                    var name = ws.Name;
                    if (!AppendSheet(result, name, errors, Positions(ws, name, errors), position =>
                    {
                        var address = position.Address;
                        var cell = ws.Range[address];
                        try { return read(name, address, cell); }
                        finally { ComRelease.Release(cell); }
                    }, token)) return result.Finish(true);
                }
                return result.Finish();
            }
            finally
            {
                if (sheets != null) ComRelease.Release([.. sheets]);
                ComRelease.Release(book);
            }
        }, token);
    }

    internal static bool AppendSheet<T>(PageBuilder<T> result, string name, bool errors,
        IEnumerable<CellRef> positions, Func<CellRef, T> read, CancellationToken token = default)
    {
        try
        {
            foreach (var position in positions)
            {
                token.ThrowIfCancellationRequested();
                if (!result.Add(() => read(position))) return false;
            }
            return true;
        }
        catch (Exception ex) when (ex is COMException or InvalidComObjectException or InvalidCastException)
        {
            throw MapComError(ex, $"{(errors ? "find_errors" : "get_formulas")} / SpecialCells / {name}");
        }
    }

    internal static RangeRef RangeBounds(ExcelRange range)
    {
        if (range is null) throw new COMException("Excel не вернул диапазон ячеек.");
        ExcelRange? rows = null, columns = null;
        try
        {
            rows = range.Rows;
            columns = range.Columns;
            return RangeRef.FromDimensions(new CellRef(range.Row, range.Column), rows.Count, columns.Count);
        }
        finally { ComRelease.Release(columns, rows); }
    }

    internal int RowsPerBlock(int columns) => Math.Max(1, _maxReadCells / columns);

    private IEnumerable<CellRef> Positions(ExcelWorksheet sheet, string name, bool errors)
    {
        var used = sheet.UsedRange;
        RangeRef bounds;
        try { bounds = RangeBounds(used); }
        finally { ComRelease.Release(used); }

        // Bound the area merge even when every other cell is a separate area.
        var height = RowsPerBlock(bounds.ColumnCount);
        for (int first = bounds.Start.Row; first <= bounds.End.Row; first += height)
        {
            var block = RangeRef.FromDimensions(new CellRef(first, bounds.Start.Column),
                Math.Min(height, bounds.End.Row - first + 1), bounds.ColumnCount);
            // Excel expands SpecialCells on a single cell to the entire worksheet.
            var range = block.Start == block.End ? sheet.Cells : sheet.Range[block.Address];
            try
            {
                var formulas = SelectAreas(name, range, XlCellType.xlCellTypeFormulas, errors);
                var all = errors ? formulas.Concat(SelectAreas(name, range, XlCellType.xlCellTypeConstants, true)) : formulas;
                foreach (var cell in MergeAreas(all))
                    if (cell.Row >= first && cell.Row <= block.End.Row) yield return cell;
            }
            finally { ComRelease.Release(range); }
        }
    }

    internal static IEnumerable<CellRef> MergeAreas(IEnumerable<RangeRef> areas)
    {
        var queue = new PriorityQueue<RangeRef, (int Row, int Column)>();
        foreach (var area in areas)
            queue.Enqueue(area, (area.Start.Row, area.Start.Column));
        while (queue.TryDequeue(out var area, out var key))
        {
            for (int col = key.Column; col <= area.End.Column; col++)
                yield return new CellRef(key.Row, col);
            if (key.Row < area.End.Row)
                queue.Enqueue(area, (key.Row + 1, key.Column));
        }
    }

    internal static ExcelRange? QuerySpecial(string name, XlCellType type, bool errors,
        Func<ExcelRange> query, Func<object?> hasFormula)
    {
        try
        {
            return query() ?? throw new COMException("Excel не подтвердил отсутствие совпадений SpecialCells.");
        }
        catch (Exception ex) when (ex is COMException or InvalidComObjectException)
        {
            string diagnostic = "";
            if (ex is COMException com && NoMatchingCells(com, errors, hasFormula,
                probe => diagnostic = $" / HasFormula HRESULT 0x{probe.HResult:X8}")) return null;

            var branch = type == XlCellType.xlCellTypeFormulas ? "formulas" : "constants";
            throw MapComError(ex,
                $"{(errors ? "find_errors" : "get_formulas")} / SpecialCells / {name} / {branch}{diagnostic}");
        }
    }

    private static IEnumerable<RangeRef> SelectAreas(string name, ExcelRange source, XlCellType type, bool errors)
    {
        ExcelRange? matches = null;
        Areas? areas = null;
        try
        {
            matches = QuerySpecial(name, type, errors,
                () => errors ? source.SpecialCells(type, XlSpecialCellsValue.xlErrors) : source.SpecialCells(type),
                () => source.HasFormula);
            if (matches == null) yield break;
            areas = matches.Areas;
            int count = areas.Count;
            for (int i = 1; i <= count; i++)
            {
                var area = areas[i];
                try { yield return RangeBounds(area); }
                finally { ComRelease.Release(area); }
            }
        }
        finally { ComRelease.Release(areas, matches); }
    }

    // Excel also reports unrelated failures as 1004. HasFormula can confirm the
    // absence of formulas, but cannot rule out errors in constant cells.
    internal static bool NoMatchingCells(COMException ex, bool errors = true, Func<object?>? hasFormula = null,
        Action<Exception>? probeFailed = null)
    {
        if (ex.HResult != unchecked((int)0x800A03EC)) return false;
        if (ex.Message.Trim().TrimEnd('.') is "No cells were found" or "Ячейки не найдены" or
            "Не найдено ни одной ячейки" or "Не найдено ни одной ячейки, удовлетворяющей указанным условиям")
            return true;
        if (errors || hasFormula is null) return false;
        try { return hasFormula() is false; }
        catch (Exception probe) when (probe is COMException or InvalidComObjectException)
        {
            probeFailed?.Invoke(probe);
            return false;
        }
    }

    private static bool MemberMissing(COMException ex) =>
        ex.HResult is unchecked((int)0x80020003) or unchecked((int)0x80020006);

    private static string FormulaText(ExcelRange cell)
    {
        try { return (string)cell.Formula2; }
        catch (COMException ex) when (MemberMissing(ex)) { return (string)cell.Formula; }
    }

    private static FormulaCell ReadFormula(string name, string address, ExcelRange cell)
    {
        string? spill = null;
        bool hasSpill;
        try { hasSpill = cell.HasSpill is true; }
        catch (COMException ex) when (MemberMissing(ex)) { hasSpill = false; }
        if (hasSpill)
        {
            var range = cell.SpillingToRange;
            try { spill = (string)range.Address[false, false]; }
            finally { ComRelease.Release(range); }
        }
        return new FormulaCell(name, address, FormulaText(cell), ConvertScalar(cell.Value2), spill);
    }

    private static CellError ReadError(string sheet, string address, ExcelRange cell) =>
        new(sheet, address, ConvertScalar(cell.Value2) as string ?? (string)cell.Text,
            cell.HasFormula is true ? FormulaText(cell) : null);
}
