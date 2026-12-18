using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Text.Json;
using OfficeDotNetMCP.Infrastructure.Com;
using OfficeDotNetMCP.Infrastructure.Io;
using OfficeDotNetMCP.Infrastructure.Office;
using ExcelApplication = Microsoft.Office.Interop.Excel.Application;
using ExcelWorkbook = Microsoft.Office.Interop.Excel.Workbook;
using ExcelWorksheet = Microsoft.Office.Interop.Excel.Worksheet;
using XlFileFormat = Microsoft.Office.Interop.Excel.XlFileFormat;
using XlWBATemplate = Microsoft.Office.Interop.Excel.XlWBATemplate;

namespace OfficeDotNetMCP.Infrastructure.Excel;

/// <summary>
/// Live-mode Excel operations via COM Interop on open workbooks: changes are recalculated
/// and shown to the user immediately. Every COM call runs on the STA dispatcher and every
/// acquired RCW is released before returning (releasing an RCW does not close the workbook).
/// </summary>
public sealed partial class ExcelLiveService(ComDispatcher dispatcher, ExcelAppManager apps, PathGuard paths)
{
    private readonly ExcelDispatcher com = new(dispatcher);

    // Keep exception translation on the Excel side of the shared STA queue.
    private sealed class ExcelDispatcher(ComDispatcher sta)
    {
        internal Task InvokeAsync(Action action, CancellationToken token, [CallerMemberName] string operation = "") =>
            InvokeAsync<object?>(() => { action(); return null; }, token, operation);

        internal Task<T> InvokeAsync<T>(Func<T> action, CancellationToken token, [CallerMemberName] string operation = "") =>
            sta.InvokeAsync(() =>
            {
                try { return action(); }
                catch (Exception ex) when (ex is COMException or InvalidComObjectException)
                {
                    throw MapComError(ex, operation);
                }
            }, token);
    }

    internal static OfficeMcpException MapComError(Exception ex, string operation)
    {
        var reason = OfficeAppHealth.IsBusyConnection(ex) ? OfficeMcpException.Busy("Excel")
            : OfficeAppHealth.IsDeadConnection(ex) ? OfficeMcpException.ExcelNotRunning() : null;
        return new OfficeMcpException(reason?.Code ?? OfficeErrorCode.ComCallFailed,
            $"{operation} (HRESULT 0x{ex.HResult:X8}): {reason?.Message ?? ex.Message}", innerException: ex);
    }

    private readonly int _maxReadCells = ExcelRangeLimits.MaxReadCells;

    internal ExcelLiveService(ComDispatcher com, ExcelAppManager apps, PathGuard paths, int maxReadCells) : this(com, apps, paths)
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxReadCells);
        _maxReadCells = maxReadCells;
    }

    public Task<WorkbookInfo[]> ListWorkbooksAsync(CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var app = apps.TryGetRunningApplication();
            if (app is null)
            {
                return [];
            }

            var result = new List<WorkbookInfo>();
            var workbooks = app.Workbooks;
            try
            {
                for (var i = 1; i <= workbooks.Count; i++)
                {
                    var workbook = workbooks[i];
                    try
                    {
                        result.Add(DescribeWorkbook(workbook));
                    }
                    finally
                    {
                        ComRelease.Release(workbook);
                    }
                }
            }
            finally
            {
                ComRelease.Release(workbooks);
            }

            return result.ToArray();
        }, cancellationToken);

    public Task<WorkbookInfo> OpenWorkbookAsync(string path, CancellationToken cancellationToken = default)
    {
        var full = paths.ValidateExistingFile(path);
        return com.InvokeAsync(() =>
        {
            var app = apps.GetOrCreateApplication();
            var workbooks = app.Workbooks;
            ExcelWorkbook? workbook = null;
            var openedHere = false;
            try
            {
                workbook = FindWorkbook(workbooks, full);
                if (workbook is not null) return DescribeWorkbook(workbook);

                FileLock.EnsureNotLocked(full);
                var existing = FindWorkbook(workbooks, Path.GetFileName(full));
                if (existing is not null)
                {
                    ComRelease.Release(existing);
                    throw OfficeMcpException.InvalidData("книга с таким именем уже открыта");
                }
                workbook = WithAlertsSuppressed(() => workbooks.Open(full, UpdateLinks: 0, ReadOnly: false,
                    Password: "", WriteResPassword: "", IgnoreReadOnlyRecommended: true, Notify: false,
                    AddToMru: false, CorruptLoad: Microsoft.Office.Interop.Excel.XlCorruptLoad.xlNormalLoad));
                openedHere = true;
                if (workbook.ReadOnly || !string.Equals(workbook.FullName, full, StringComparison.OrdinalIgnoreCase))
                    throw OfficeMcpException.InvalidData("Excel не открыл исходную книгу для записи");
                return DescribeWorkbook(workbook);
            }
            catch
            {
                if (openedHere)
                {
                    try { WithAlertsSuppressed(() => workbook!.Close(SaveChanges: false)); }
                    catch (Exception ex) { apps.WarnCleanup(ex); }
                }
                throw;
            }
            finally
            {
                ComRelease.Release(workbook, workbooks);
            }
        }, cancellationToken);
    }

    public Task<WorkbookInfo> CreateWorkbookAsync(string? path = null, IReadOnlyList<SheetSeed>? sheets = null,
        CancellationToken cancellationToken = default)
    {
        string? full = null;
        if (path is not null)
        {
            full = paths.ValidateFilePath(path);
            if (File.Exists(full))
            {
                throw OfficeMcpException.FileAlreadyExists(full);
            }
        }

        var seeds = sheets is null or { Count: 0 } ? [new SheetSeed("Sheet1")] : sheets;
        foreach (var seed in seeds)
        {
            OpenXmlWorkbookService.ValidateSheetName(seed.Name);
        }

        if (seeds.Select(s => s.Name).Distinct(StringComparer.OrdinalIgnoreCase).Count() != seeds.Count)
        {
            throw OfficeMcpException.InvalidData("имена листов должны быть уникальны");
        }

        // Validate every seed grid/range before Workbooks.Add so invalid input never
        // leaves a new unsaved workbook open.
        var grids = new (object?[,]? Values, CellRef Start)[seeds.Count];
        for (var i = 0; i < seeds.Count; i++)
        {
            if (seeds[i].Data is not { Length: > 0 })
            {
                continue;
            }
            var grid = JsonCell.ToGrid(seeds[i].Data!);
            var start = CellRef.Parse(seeds[i].StartCell);
            ExcelRangeLimits.CheckDense(grid.GetLength(0), grid.GetLength(1));
            RangeRef.FromDimensions(start, grid.GetLength(0), grid.GetLength(1));
            grids[i] = (grid, start);
        }

        return com.InvokeAsync(() =>
        {
            var app = apps.GetOrCreateApplication();
            var workbooks = app.Workbooks;
            ExcelWorkbook? wb = null;
            try
            {
                wb = WithAlertsSuppressed(() => workbooks.Add(XlWBATemplate.xlWBATWorksheet));
                try
                {
                    var worksheets = wb.Worksheets;
                    try
                    {
                        var current = (ExcelWorksheet)worksheets[1];
                        try
                        {
                            current.Name = seeds[0].Name;
                            for (var k = 1; k < seeds.Count; k++)
                            {
                                // Rename immediately after Add so default names never collide with seeds.
                                var added = WithAlertsSuppressed(() => (ExcelWorksheet)worksheets.Add(After: current));
                                ComRelease.Release(current);
                                current = added;
                                current.Name = seeds[k].Name;
                            }
                        }
                        finally
                        {
                            ComRelease.Release(current);
                        }
                    }
                    finally
                    {
                        ComRelease.Release(worksheets);
                    }

                    for (var i = 0; i < seeds.Count; i++)
                    {
                        if (grids[i].Values is not { } grid)
                        {
                            continue;
                        }
                        var start = grids[i].Start;
                        var ws = GetWorksheet(wb, seeds[i].Name);
                        Microsoft.Office.Interop.Excel.Range? anchor = null;
                        Microsoft.Office.Interop.Excel.Range? target = null;
                        try
                        {
                            anchor = ws.Range[start.Address];
                            target = anchor.Resize[grid.GetLength(0), grid.GetLength(1)];
                            target.Value2 = grid;
                        }
                        finally
                        {
                            ComRelease.Release(target, anchor, ws);
                        }
                    }

                    if (full is not null)
                    {
                        SaveAsNewFile(wb, full);
                    }

                    return DescribeWorkbook(wb);
                }
                catch
                {
                    // A workbook created by this call must not stay open when a later
                    // initialization step fails.
                    try
                    {
                        WithAlertsSuppressed(() => wb.Close(SaveChanges: false));
                    }
                    catch (System.Runtime.InteropServices.COMException)
                    {
                    }
                    throw;
                }
            }
            finally
            {
                ComRelease.Release(wb, workbooks);
            }
        }, cancellationToken);
    }

    public Task<RangeData> ReadRangeAsync(string workbook, string sheet, string? range = null, CancellationToken cancellationToken = default)
    {
        RangeRef? requested = range is null ? null : RangeRef.Parse(range);
        return com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            Microsoft.Office.Interop.Excel.Range? rng = null;
            try
            {
                ws = GetWorksheet(wb, sheet);
                if (requested is null)
                {
                    var used = ws.UsedRange;
                    try { requested = RangeRef.Parse((string)used.Address[false, false]); }
                    finally { ComRelease.Release(used); }
                }

                var (page, next) = ExcelRangeLimits.ReadPage(requested.Value, _maxReadCells, live: true);
                rng = ws.Range[page.Address];
                var rows = page.RowCount;
                var columns = page.ColumnCount;
                var values = ToGrid(rng.Value2, rows, columns);
                var formulas = ToGrid(rng.Formula, rows, columns);
                // Literal text can start with '='; HasFormula is true/false for a uniform
                // range and DBNull for a mixed one, where each '=' candidate is checked.
                var hasFormula = rng.HasFormula;
                var address = (string)rng.Address[false, false];

                var data = new CellData[rows][];
                for (var r = 0; r < rows; r++)
                {
                    data[r] = new CellData[columns];
                    for (var c = 0; c < columns; c++)
                    {
                        string? formula = null;
                        if (formulas[r, c] is string f && f.StartsWith('='))
                        {
                            if (hasFormula is true)
                            {
                                formula = f;
                            }
                            else if (hasFormula is DBNull)
                            {
                                var cell = (Microsoft.Office.Interop.Excel.Range)rng.Cells[r + 1, c + 1];
                                try
                                {
                                    if (cell.HasFormula is true)
                                    {
                                        formula = f;
                                    }
                                }
                                finally
                                {
                                    ComRelease.Release(cell);
                                }
                            }
                        }
                        data[r][c] = new CellData(values[r, c], formula);
                    }
                }

                return new RangeData(sheet, address, data, requested.Value.Address, next != null, next);
            }
            finally
            {
                ComRelease.Release(rng, ws, wb);
            }
        }, cancellationToken);
    }

    public Task<string> WriteRangeAsync(string workbook, string sheet, string startCell, JsonElement[][] values, bool formula2 = false, CancellationToken cancellationToken = default)
    {
        var grid = JsonCell.ToGrid(values);
        var start = CellRef.Parse(startCell);
        ExcelRangeLimits.CheckDense(grid.GetLength(0), grid.GetLength(1));
        var bounds = RangeRef.FromDimensions(start, grid.GetLength(0), grid.GetLength(1));

        return com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            Microsoft.Office.Interop.Excel.Range? anchor = null;
            Microsoft.Office.Interop.Excel.Range? target = null;
            try
            {
                ws = GetWorksheet(wb, sheet);
                anchor = ws.Range[start.Address];
                target = anchor.Resize[grid.GetLength(0), grid.GetLength(1)];
                if (formula2)
                {
                    // Formula2 writes modern dynamic-array formulas without implicit-intersection '@'.
                    target.Formula2 = grid;
                }
                else
                {
                    // Assigning "=..." strings via Value2 makes Excel treat them as formulas.
                    target.Value2 = grid;
                }

                return (string)target.Address[false, false];
            }
            finally
            {
                ComRelease.Release(target, anchor, ws, wb);
            }
        }, cancellationToken);
    }

    public Task SaveAsync(string workbook, string? path = null, CancellationToken cancellationToken = default)
    {
        string? full = null;
        if (path is not null)
        {
            full = paths.ValidateFilePath(path);
            if (File.Exists(full))
            {
                throw OfficeMcpException.FileAlreadyExists(full);
            }
        }

        return com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            try
            {
                if (full is not null)
                {
                    SaveAsNewFile(wb, full);
                    return;
                }

                SaveInPlace(wb);
            }
            finally
            {
                ComRelease.Release(wb);
            }
        }, cancellationToken);
    }

    /// <summary>
    /// SaveAs to a destination that must not exist. The name is reserved atomically
    /// (FileMode.CreateNew) on the STA right before saving, so a file that appeared after
    /// the pre-queue File.Exists check is never overwritten — SaveAs replaces only the
    /// empty placeholder created here. On success the workbook stays bound to the new path.
    /// </summary>
    private void SaveAsNewFile(ExcelWorkbook wb, string full)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(full)!);
        try
        {
            using (new FileStream(full, FileMode.CreateNew, FileAccess.Write, FileShare.None)) { }
        }
        catch (IOException) when (File.Exists(full))
        {
            throw OfficeMcpException.FileAlreadyExists(full);
        }
        try
        {
            WithAlertsSuppressed(() => wb.SaveAs(full, XlFileFormat.xlOpenXMLWorkbook));
        }
        catch
        {
            // Do not leave the empty placeholder behind when the save itself failed.
            try
            {
                if (new FileInfo(full).Length == 0)
                {
                    File.Delete(full);
                }
            }
            catch (IOException)
            {
            }
            throw;
        }
    }

    private void SaveInPlace(ExcelWorkbook wb)
    {
        if (string.IsNullOrEmpty(wb.Path)) throw OfficeMcpException.WorkbookNeverSaved(wb.Name);
        if (wb.ReadOnly) throw OfficeMcpException.InvalidData("книга доступна только для чтения");
        WithAlertsSuppressed(() => wb.Save());
        if (!wb.Saved) throw OfficeMcpException.InvalidData("Excel не подтвердил сохранение книги");
    }

    public Task CloseWorkbookAsync(string workbook, bool saveChanges = false, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            OfficeClose.CloseAndCleanup(
                () =>
                {
                    if (saveChanges) SaveInPlace(wb);
                    WithAlertsSuppressed(() => wb.Close(SaveChanges: false));
                },
                () =>
                {
                    ComRelease.Release(wb);
                    apps.QuitIfIdle();
                },
                apps.WarnCleanup);
        }, cancellationToken);

    private ExcelWorkbook AcquireWorkbook(string nameOrPath)
    {
        var app = apps.TryGetRunningApplication() ?? throw OfficeMcpException.ExcelNotRunning();
        var workbooks = app.Workbooks;
        try
        {
            return FindWorkbook(workbooks, nameOrPath)
                ?? throw OfficeMcpException.WorkbookNotOpen(nameOrPath);
        }
        finally
        {
            ComRelease.Release(workbooks);
        }
    }

    private static ExcelWorkbook? FindWorkbook(Microsoft.Office.Interop.Excel.Workbooks workbooks, string nameOrPath)
    {
        for (var i = 1; i <= workbooks.Count; i++)
        {
            var workbook = workbooks[i];
            var fullName = (string)workbook.FullName;
            var name = (string)workbook.Name;
            if (string.Equals(fullName, nameOrPath, StringComparison.OrdinalIgnoreCase) ||
                string.Equals(name, nameOrPath, StringComparison.OrdinalIgnoreCase))
            {
                return workbook;
            }

            ComRelease.Release(workbook);
        }

        return null;
    }

    private static ExcelWorksheet GetWorksheet(ExcelWorkbook workbook, string sheet)
    {
        var sheets = workbook.Worksheets;
        try
        {
            for (var i = 1; i <= sheets.Count; i++)
            {
                var ws = (ExcelWorksheet)sheets[i];
                if (string.Equals(ws.Name, sheet, StringComparison.OrdinalIgnoreCase))
                {
                    return ws;
                }

                ComRelease.Release(ws);
            }

            throw OfficeMcpException.SheetNotFound(sheet, workbook.Name);
        }
        finally
        {
            ComRelease.Release(sheets);
        }
    }

    private static WorkbookInfo DescribeWorkbook(ExcelWorkbook workbook)
    {
        var sheets = workbook.Worksheets;
        try
        {
            var names = new string[sheets.Count];
            for (var i = 1; i <= sheets.Count; i++)
            {
                var ws = (ExcelWorksheet)sheets[i];
                names[i - 1] = ws.Name;
                ComRelease.Release(ws);
            }

            return new WorkbookInfo(workbook.Name, workbook.FullName, names);
        }
        finally
        {
            ComRelease.Release(sheets);
        }
    }

    private static object?[,] ToGrid(object? raw, int rows, int columns)
    {
        var grid = new object?[rows, columns];
        if (raw is object[,] array)
        {
            // COM safe arrays are 1-based.
            for (var r = 1; r <= rows; r++)
            {
                for (var c = 1; c <= columns; c++)
                {
                    grid[r - 1, c - 1] = array[r, c];
                }
            }
        }
        else
        {
            grid[0, 0] = raw;
        }

        return grid;
    }
}
