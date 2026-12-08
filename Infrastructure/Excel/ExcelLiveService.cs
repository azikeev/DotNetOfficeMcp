using System.Text.Json;
using OfficeDotNetMCP.Infrastructure.Com;
using OfficeDotNetMCP.Infrastructure.Io;
using OfficeDotNetMCP.Infrastructure.Office;
using ExcelApplication = Microsoft.Office.Interop.Excel.Application;
using ExcelWorkbook = Microsoft.Office.Interop.Excel.Workbook;
using ExcelWorksheet = Microsoft.Office.Interop.Excel.Worksheet;

namespace OfficeDotNetMCP.Infrastructure.Excel;

/// <summary>
/// Live-mode Excel operations via COM Interop on open workbooks: changes are recalculated
/// and shown to the user immediately. Every COM call runs on the STA dispatcher and every
/// acquired RCW is released before returning (releasing an RCW does not close the workbook).
/// </summary>
public sealed partial class ExcelLiveService(ComDispatcher com, ExcelAppManager apps, PathGuard paths)
{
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
            try
            {
                workbook = FindWorkbook(workbooks, full) ?? workbooks.Open(full);
                return DescribeWorkbook(workbook);
            }
            finally
            {
                ComRelease.Release(workbook, workbooks);
            }
        }, cancellationToken);
    }

    public Task<RangeData> ReadRangeAsync(string workbook, string sheet, string? range = null, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            Microsoft.Office.Interop.Excel.Range? rng = null;
            try
            {
                ws = GetWorksheet(wb, sheet);
                rng = range is null ? ws.UsedRange : ws.Range[range];

                var rows = rng.Rows.Count;
                var columns = rng.Columns.Count;
                var values = ToGrid(rng.Value2, rows, columns);
                var formulas = ToGrid(rng.Formula, rows, columns);
                var address = (string)rng.Address[false, false];

                var data = new CellData[rows][];
                for (var r = 0; r < rows; r++)
                {
                    data[r] = new CellData[columns];
                    for (var c = 0; c < columns; c++)
                    {
                        var formula = formulas[r, c] as string;
                        data[r][c] = new CellData(values[r, c], formula is not null && formula.StartsWith('=') ? formula : null);
                    }
                }

                return new RangeData(sheet, address, data);
            }
            finally
            {
                ComRelease.Release(rng, ws, wb);
            }
        }, cancellationToken);

    public Task<string> WriteRangeAsync(string workbook, string sheet, string startCell, JsonElement[][] values, bool formula2 = false, CancellationToken cancellationToken = default)
    {
        var grid = JsonCell.ToGrid(values);
        var start = CellRef.Parse(startCell);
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

    public Task SaveAsync(string workbook, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            try
            {
                if (string.IsNullOrEmpty(wb.Path))
                {
                    throw OfficeMcpException.WorkbookNeverSaved(wb.Name);
                }

                wb.Save();
            }
            finally
            {
                ComRelease.Release(wb);
            }
        }, cancellationToken);

    public Task CloseWorkbookAsync(string workbook, bool saveChanges = false, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            try
            {
                wb.Close(SaveChanges: saveChanges);
            }
            finally
            {
                ComRelease.Release(wb);
            }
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
