using OfficeDotNetMCP.Infrastructure.Com;
using OfficeDotNetMCP.Infrastructure.Office;
using ExcelApplication = Microsoft.Office.Interop.Excel.Application;
using ExcelRange = Microsoft.Office.Interop.Excel.Range;
using ExcelWorkbook = Microsoft.Office.Interop.Excel.Workbook;
using ExcelWorksheet = Microsoft.Office.Interop.Excel.Worksheet;

namespace OfficeDotNetMCP.Infrastructure.Excel;

/// <summary>
/// Live-mode workbook/sheet structure operations (stage 3.2). Excel adjusts formula
/// references, names and formats automatically on insert/delete/rename/move.
/// </summary>
public sealed partial class ExcelLiveService
{
    public Task<string[]> AddSheetAsync(string workbook, string name, int? position = null, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            OpenXmlWorkbookService.ValidateSheetName(name);
            var wb = AcquireWorkbook(workbook);
            Microsoft.Office.Interop.Excel.Sheets? worksheets = null;
            ExcelWorksheet? last = null;
            ExcelWorksheet? added = null;
            var mutated = false;
            try
            {
                CheckStructureEditable(wb);
                EnsureNameFree(wb, name, exclude: null);
                var names = SheetNames(wb);
                // Validate before mutating so a bad position never leaves a stray sheet behind.
                CheckInsertPosition(position, names.Length);

                worksheets = wb.Worksheets;
                last = GetWorksheet(wb, names[^1]);
                // Rename immediately after Add so the localized default name never collides.
                added = WithAlertsSuppressed(() => (ExcelWorksheet)worksheets.Add(After: last));
                mutated = true;
                added.Name = name;
                if (position is { } pos)
                {
                    MoveWithin(wb, added, name, pos);
                }

                return SheetNames(wb);
            }
            catch (Exception ex) when (mutated && ex is not OfficeMcpException)
            {
                throw UncertainMutation("добавление листа", ex);
            }
            finally
            {
                ComRelease.Release(added, last, worksheets, wb);
            }
        }, cancellationToken);

    public Task<string[]> DeleteSheetAsync(string workbook, string sheet, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            try
            {
                ws = GetWorksheet(wb, sheet);
                if (SheetNames(wb).Length == 1)
                {
                    throw OfficeMcpException.InvalidData("в книге должен остаться хотя бы один лист");
                }

                // Deleting a sheet normally shows a confirmation dialog.
                WithAlertsSuppressed(() => ws.Delete());
                return SheetNames(wb);
            }
            finally
            {
                ComRelease.Release(ws, wb);
            }
        }, cancellationToken);

    public Task<string> RenameSheetAsync(string workbook, string sheet, string newName, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            try
            {
                OpenXmlWorkbookService.ValidateSheetName(newName);
                ws = GetWorksheet(wb, sheet);
                EnsureNameFree(wb, newName, sheet);
                ws.Name = newName;
                return newName;
            }
            finally
            {
                ComRelease.Release(ws, wb);
            }
        }, cancellationToken);

    public Task<string[]> MoveSheetAsync(string workbook, string sheet, int position, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            try
            {
                ws = GetWorksheet(wb, sheet);
                CheckStructureEditable(wb);
                MoveWithin(wb, ws, sheet, position);
                return SheetNames(wb);
            }
            finally
            {
                ComRelease.Release(ws, wb);
            }
        }, cancellationToken);

    public Task<string[]> CopySheetAsync(string workbook, string sheet, string newName, int? position = null, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            ExcelWorksheet? last = null;
            ExcelWorksheet? copy = null;
            var mutated = false;
            try
            {
                OpenXmlWorkbookService.ValidateSheetName(newName);
                ws = GetWorksheet(wb, sheet);
                CheckStructureEditable(wb);
                EnsureNameFree(wb, newName, exclude: null);
                var names = SheetNames(wb);
                // Validate position and name against all tabs before ws.Copy creates the clone.
                CheckInsertPosition(position, names.Length);
                last = GetWorksheet(wb, names[^1]);
                WithAlertsSuppressed(() => ws.Copy(After: last));
                mutated = true;
                var after = SheetNames(wb);
                if (after.Length != names.Length + 1 || !after.Take(names.Length).SequenceEqual(names))
                    throw OfficeMcpException.InvalidData("Excel не подтвердил расположение копии листа");
                copy = GetWorksheet(wb, after[^1]);
                copy.Name = newName;
                if (position is { } pos)
                {
                    MoveWithin(wb, copy, newName, pos);
                }

                return SheetNames(wb);
            }
            catch (Exception ex) when (mutated && ex is not OfficeMcpException)
            {
                throw UncertainMutation("копирование листа", ex);
            }
            finally
            {
                ComRelease.Release(copy, last, ws, wb);
            }
        }, cancellationToken);

    public Task<string> InsertRowsAsync(string workbook, string sheet, int startRow, int count = 1, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var (start, end) = ValidateBand(startRow, count, CellRef.MaxRow);
            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            ExcelRange? rng = null;
            try
            {
                ws = GetWorksheet(wb, sheet);
                rng = ws.Range[$"{start}:{end}"];
                rng.Insert(Microsoft.Office.Interop.Excel.XlInsertShiftDirection.xlShiftDown);
                return $"{start}:{end}";
            }
            finally
            {
                ComRelease.Release(rng, ws, wb);
            }
        }, cancellationToken);

    public Task<string> DeleteRowsAsync(string workbook, string sheet, int startRow, int count = 1, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var (start, end) = ValidateBand(startRow, count, CellRef.MaxRow);
            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            ExcelRange? rng = null;
            try
            {
                ws = GetWorksheet(wb, sheet);
                rng = ws.Range[$"{start}:{end}"];
                rng.Delete(Microsoft.Office.Interop.Excel.XlDeleteShiftDirection.xlShiftUp);
                return $"{start}:{end}";
            }
            finally
            {
                ComRelease.Release(rng, ws, wb);
            }
        }, cancellationToken);

    public Task<string> InsertColumnsAsync(string workbook, string sheet, string startColumn, int count = 1, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var (start, end) = ValidateBand(CellRef.ParseColumn(startColumn), count, CellRef.MaxColumn);
            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            ExcelRange? rng = null;
            try
            {
                ws = GetWorksheet(wb, sheet);
                rng = ws.Range[$"{CellRef.ColumnName(start)}:{CellRef.ColumnName(end)}"];
                rng.Insert(Microsoft.Office.Interop.Excel.XlInsertShiftDirection.xlShiftToRight);
                return $"{CellRef.ColumnName(start)}:{CellRef.ColumnName(end)}";
            }
            finally
            {
                ComRelease.Release(rng, ws, wb);
            }
        }, cancellationToken);

    public Task<string> DeleteColumnsAsync(string workbook, string sheet, string startColumn, int count = 1, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var (start, end) = ValidateBand(CellRef.ParseColumn(startColumn), count, CellRef.MaxColumn);
            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            ExcelRange? rng = null;
            try
            {
                ws = GetWorksheet(wb, sheet);
                rng = ws.Range[$"{CellRef.ColumnName(start)}:{CellRef.ColumnName(end)}"];
                rng.Delete(Microsoft.Office.Interop.Excel.XlDeleteShiftDirection.xlShiftToLeft);
                return $"{CellRef.ColumnName(start)}:{CellRef.ColumnName(end)}";
            }
            finally
            {
                ComRelease.Release(rng, ws, wb);
            }
        }, cancellationToken);

    public Task<string> MergeCellsAsync(string workbook, string sheet, string range, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var bounds = RangeRef.Parse(range);
            if (bounds.Start == bounds.End)
            {
                throw OfficeMcpException.InvalidData("объединение требует диапазон минимум из двух ячеек");
            }

            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            ExcelRange? rng = null;
            try
            {
                ws = GetWorksheet(wb, sheet);
                rng = ws.Range[bounds.Address];
                // Merging cells with several values shows a warning dialog.
                WithAlertsSuppressed(() => rng.Merge());
                return bounds.Address;
            }
            finally
            {
                ComRelease.Release(rng, ws, wb);
            }
        }, cancellationToken);

    public Task<string[]> UnmergeCellsAsync(string workbook, string sheet, string range, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var bounds = RangeRef.Parse(range);
            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            ExcelRange? rng = null;
            ExcelRange? used = null;
            ExcelRange? scan = null;
            try
            {
                ws = GetWorksheet(wb, sheet);
                rng = ws.Range[bounds.Address];
                used = ws.UsedRange;
                var app = apps.TryGetRunningApplication()!;
                scan = app.Intersect(rng, used);

                var areas = new SortedSet<string>(StringComparer.OrdinalIgnoreCase);
                if (scan is not null)
                {
                    foreach (ExcelRange cell in scan)
                    {
                        ExcelRange? mergeArea = null;
                        try
                        {
                            if ((bool)cell.MergeCells)
                            {
                                mergeArea = cell.MergeArea;
                                areas.Add((string)mergeArea.Address[false, false]);
                            }
                        }
                        finally
                        {
                            ComRelease.Release(mergeArea, cell);
                        }
                    }
                }

                rng.UnMerge();
                return areas.ToArray();
            }
            finally
            {
                ComRelease.Release(scan, used, rng, ws, wb);
            }
        }, cancellationToken);

    public Task<string> SetRowsAsync(string workbook, string sheet, int startRow, int count = 1, double? height = null, bool? hidden = null, CancellationToken cancellationToken = default)
    {
        var (start, end) = ValidateBand(startRow, count, CellRef.MaxRow);
        OpenXmlWorkbookService.ValidateRowSettings(height, hidden);
        return com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            ExcelRange? rng = null;
            try
            {
                ws = GetWorksheet(wb, sheet);
                rng = ws.Range[$"{start}:{end}"];
                if (height is { } h)
                {
                    rng.RowHeight = h;
                }

                if (hidden is { } hide)
                {
                    // Range.Hidden only works on a true EntireRow object (not ws.Range["5:5"]).
                    var entire = rng.EntireRow;
                    try { entire.Hidden = hide; }
                    finally { ComRelease.Release(entire); }
                }

                return $"{start}:{end}";
            }
            finally
            {
                ComRelease.Release(rng, ws, wb);
            }
        }, cancellationToken);

    }

    public Task<string> SetColumnsAsync(string workbook, string sheet, string startColumn, int count = 1, double? width = null, bool? hidden = null, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var (start, end) = ValidateBand(CellRef.ParseColumn(startColumn), count, CellRef.MaxColumn);
            if (width is not null and (< 0 or > 255))
            {
                throw OfficeMcpException.InvalidData("ширина столбца должна быть от 0 до 255 символов");
            }

            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            ExcelRange? rng = null;
            try
            {
                ws = GetWorksheet(wb, sheet);
                rng = ws.Range[$"{CellRef.ColumnName(start)}:{CellRef.ColumnName(end)}"];
                if (width is { } w2)
                {
                    rng.ColumnWidth = w2;
                }

                if (hidden is { } hide)
                {
                    // Range.Hidden only works on a true EntireColumn object (not ws.Range["C:C"]).
                    var entire = rng.EntireColumn;
                    entire.Hidden = hide;
                    ComRelease.Release(entire);
                }

                return $"{CellRef.ColumnName(start)}:{CellRef.ColumnName(end)}";
            }
            finally
            {
                ComRelease.Release(rng, ws, wb);
            }
        }, cancellationToken);

    public Task<SheetVisibilityResult> SetSheetVisibilityAsync(string workbook, string sheet, bool visible, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            try
            {
                ws = GetWorksheet(wb, sheet);
                if (!visible)
                {
                    EnsureNotLastVisible(wb, ws);
                    ws.Visible = Microsoft.Office.Interop.Excel.XlSheetVisibility.xlSheetHidden;
                }
                else
                {
                    ws.Visible = Microsoft.Office.Interop.Excel.XlSheetVisibility.xlSheetVisible;
                }

                return new SheetVisibilityResult(sheet, visible);
            }
            finally
            {
                ComRelease.Release(ws, wb);
            }
        }, cancellationToken);

    public Task<FreezePanesResult> FreezePanesAsync(string workbook, string sheet, string cell, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var anchor = CellRef.Parse(cell);
            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            Microsoft.Office.Interop.Excel.Window? window = null;
            try
            {
                ws = GetWorksheet(wb, sheet);
                ws.Activate();
                var app = apps.TryGetRunningApplication()!;
                window = app.ActiveWindow
                    ?? throw OfficeMcpException.InvalidData("у Excel нет активного окна (возможно, окно свёрнуто или скрыто)");

                window.FreezePanes = false;
                window.SplitRow = 0;
                window.SplitColumn = 0;
                if (anchor is { Row: 1, Column: 1 })
                {
                    return new FreezePanesResult(sheet, null);
                }

                window.ScrollRow = 1;
                window.ScrollColumn = 1;
                window.SplitRow = anchor.Row - 1;
                window.SplitColumn = anchor.Column - 1;
                window.FreezePanes = true;
                return new FreezePanesResult(sheet, anchor.Address);
            }
            finally
            {
                ComRelease.Release(window, ws, wb);
            }
        }, cancellationToken);

    private static (int Start, int End) ValidateBand(int start, int count, int max) =>
        ExcelRangeLimits.Band(start, count, max);

    private static string[] SheetNames(ExcelWorkbook wb)
    {
        var sheets = wb.Worksheets;
        try
        {
            var names = new string[sheets.Count];
            for (var i = 1; i <= sheets.Count; i++)
            {
                var ws = (ExcelWorksheet)sheets[i];
                names[i - 1] = ws.Name;
                ComRelease.Release(ws);
            }

            return names;
        }
        finally
        {
            ComRelease.Release(sheets);
        }
    }

    private static void EnsureNameFree(ExcelWorkbook wb, string name, string? exclude)
    {
        if (AllSheetNames(wb).Any(n => string.Equals(n, name, StringComparison.OrdinalIgnoreCase) &&
                                       !string.Equals(n, exclude, StringComparison.OrdinalIgnoreCase)))
        {
            throw OfficeMcpException.InvalidData($"лист '{name}' уже существует");
        }
    }

    /// <summary>Names of every tab (worksheets and chart sheets) so a new sheet name cannot collide
    /// with a chart sheet that SheetNames (worksheets only) would miss.</summary>
    private static string[] AllSheetNames(ExcelWorkbook wb)
    {
        var sheets = wb.Sheets;
        try
        {
            var names = new string[sheets.Count];
            for (var i = 1; i <= sheets.Count; i++)
            {
                dynamic sheet = sheets[i];
                names[i - 1] = (string)sheet.Name;
                ComRelease.Release((object)sheet);
            }

            return names;
        }
        finally
        {
            ComRelease.Release(sheets);
        }
    }

    /// <summary>Valid 1-based insert position for Add/Copy: 1…sheetCount+1 (the new tab may go last).</summary>
    private static void CheckInsertPosition(int? position, int sheetCount)
    {
        if (position is { } p && (p < 1 || p > sheetCount + 1))
        {
            throw OfficeMcpException.InvalidData($"позиция должна быть от 1 до {sheetCount + 1}");
        }
    }

    /// <summary>A COM failure after an irreversible change leaves the workbook in an unconfirmed
    /// state; the caller must inspect it before retrying (the dispatcher never retries).</summary>
    private static OfficeMcpException UncertainMutation(string operation, Exception inner) =>
        new(OfficeErrorCode.ComCallFailed,
            $"{operation} прервано после изменения книги",
            "состояние не подтверждено — проверьте книгу перед повтором",
            inner);

    private static void EnsureNotLastVisible(ExcelWorkbook wb, ExcelWorksheet target)
    {
        var sheets = wb.Worksheets;
        try
        {
            var visibleCount = 0;
            for (var i = 1; i <= sheets.Count; i++)
            {
                var ws = (ExcelWorksheet)sheets[i];
                try
                {
                    if (ws.Visible == Microsoft.Office.Interop.Excel.XlSheetVisibility.xlSheetVisible)
                    {
                        visibleCount++;
                    }
                }
                finally
                {
                    ComRelease.Release(ws);
                }
            }

            if (visibleCount <= 1 && target.Visible == Microsoft.Office.Interop.Excel.XlSheetVisibility.xlSheetVisible)
            {
                throw OfficeMcpException.InvalidData("нельзя скрыть последний видимый лист книги");
            }
        }
        finally
        {
            ComRelease.Release(sheets);
        }
    }

    private static void CheckStructureEditable(ExcelWorkbook wb)
    {
        if (wb.ProtectStructure)
            throw OfficeMcpException.InvalidData("структура книги защищена");
    }

    /// <summary>Moves a sheet to a final 1-based position within its workbook.</summary>
    private void MoveWithin(ExcelWorkbook wb, ExcelWorksheet ws, string sheet, int position)
    {
        var names = SheetNames(wb);
        if (position < 1 || position > names.Length)
        {
            throw OfficeMcpException.InvalidData($"позиция должна быть от 1 до {names.Length}");
        }

        var currentIndex = Array.FindIndex(names, n => string.Equals(n, sheet, StringComparison.OrdinalIgnoreCase)) + 1;
        if (currentIndex == position)
        {
            return;
        }

        ExcelWorksheet? anchor = null;
        try
        {
            if (position == names.Length)
            {
                anchor = GetWorksheet(wb, names[^1]);
                WithAlertsSuppressed(() => ws.Move(After: anchor));
            }
            else
            {
                // When moving forward, the sheet currently at 'position' slides left, so aim one past it.
                var anchorName = names[currentIndex < position ? position : position - 1];
                anchor = GetWorksheet(wb, anchorName);
                WithAlertsSuppressed(() => ws.Move(Before: anchor));
            }
        }
        finally
        {
            ComRelease.Release(anchor);
        }
    }

    /// <summary>Runs an action with Excel confirmation dialogs suppressed, restoring the previous setting.</summary>
    private void WithAlertsSuppressed(Action action) =>
        WithAlertsSuppressed<object?>(() => { action(); return null; });

    private T WithAlertsSuppressed<T>(Func<T> action)
    {
        var app = apps.TryGetRunningApplication() ?? throw OfficeMcpException.ExcelNotRunning();
        var old = app.DisplayAlerts;
        app.DisplayAlerts = false;
        try
        {
            return action();
        }
        finally
        {
            app.DisplayAlerts = old;
        }
    }
}
