using System.Runtime.InteropServices;
using OfficeDotNetMCP.Infrastructure.Com;
using OfficeDotNetMCP.Infrastructure.Office;
using ExcelInterop = Microsoft.Office.Interop.Excel;
using ExcelRange = Microsoft.Office.Interop.Excel.Range;
using ExcelWorkbook = Microsoft.Office.Interop.Excel.Workbook;
using ExcelWorksheet = Microsoft.Office.Interop.Excel.Worksheet;

namespace OfficeDotNetMCP.Infrastructure.Excel;

/// <summary>
/// Stage 3.1: formula operations and auditing in live mode. All formulas are exchanged
/// in the invariant .Formula/.Formula2 form (English function names, commas) - never
/// .FormulaLocal, so results do not depend on the Excel UI locale.
/// </summary>
public sealed partial class ExcelLiveService
{
    private const int MaxTraceCells = 2000;

    // Excel returns error values from Evaluate/Value2 as these int codes.
    private static readonly Dictionary<int, string> ErrorTexts = new()
    {
        [2000] = "#NULL!",
        [2007] = "#DIV/0!",
        [2015] = "#VALUE!",
        [2023] = "#REF!",
        [2029] = "#NAME?",
        [2036] = "#NUM!",
        [2042] = "#N/A",
    };

    public Task<EvaluationResult> EvaluateAsync(string workbook, string sheet, string expression, CancellationToken cancellationToken = default)
    {
        if (string.IsNullOrWhiteSpace(expression))
        {
            throw OfficeMcpException.InvalidData("выражение пусто");
        }

        return com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            try
            {
                ws = GetWorksheet(wb, sheet);
                var raw = ws.Evaluate(expression);
                return new EvaluationResult(expression, ConvertEvalResult(raw));
            }
            catch (COMException ex)
            {
                throw OfficeMcpException.InvalidData($"не удалось вычислить выражение '{expression}': {ex.Message}");
            }
            finally
            {
                ComRelease.Release(ws, wb);
            }
        }, cancellationToken);
    }

    public Task<RecalcResult> RecalculateAsync(
        string? workbook = null, string? sheet = null, string? range = null,
        bool fullRebuild = false, string? mode = null, CancellationToken cancellationToken = default)
    {
        if (sheet is not null && workbook is null)
        {
            throw OfficeMcpException.InvalidData("для пересчёта листа укажите книгу (workbook)");
        }

        if (range is not null && sheet is null)
        {
            throw OfficeMcpException.InvalidData("для пересчёта диапазона укажите лист (sheet) и книгу (workbook)");
        }

        mode = mode?.ToLowerInvariant();
        if (mode is not (null or "automatic" or "manual"))
        {
            throw OfficeMcpException.InvalidData("режим пересчёта (mode) должен быть 'automatic' или 'manual'");
        }

        if (range is not null)
        {
            RangeRef.Parse(range);
        }

        return com.InvokeAsync(() =>
        {
            var app = apps.TryGetRunningApplication() ?? throw OfficeMcpException.ExcelNotRunning();
            ExcelWorkbook? wb = null;
            ExcelWorksheet? ws = null;
            ExcelRange? rng = null;
            try
            {
                if (workbook is not null)
                {
                    wb = AcquireWorkbook(workbook);
                }

                if (mode is not null)
                {
                    app.Calculation = mode == "manual"
                        ? ExcelInterop.XlCalculation.xlCalculationManual
                        : ExcelInterop.XlCalculation.xlCalculationAutomatic;
                }

                string scope;
                if (fullRebuild)
                {
                    app.CalculateFullRebuild();
                    scope = "application (full rebuild)";
                }
                else if (range is not null)
                {
                    ws = GetWorksheet(wb!, sheet!);
                    rng = ws.Range[range];
                    rng.Calculate();
                    scope = $"{sheet}!{range}";
                }
                else if (sheet is not null)
                {
                    ws = GetWorksheet(wb!, sheet);
                    ws.Calculate();
                    scope = $"{wb!.Name}:{sheet}";
                }
                else if (wb is not null)
                {
                    var sheets = wb.Worksheets;
                    try
                    {
                        for (var i = 1; i <= sheets.Count; i++)
                        {
                            var sheetWs = (ExcelWorksheet)sheets[i];
                            try
                            {
                                sheetWs.Calculate();
                            }
                            finally
                            {
                                ComRelease.Release(sheetWs);
                            }
                        }
                    }
                    finally
                    {
                        ComRelease.Release(sheets);
                    }

                    scope = wb.Name;
                }
                else
                {
                    app.Calculate();
                    scope = "application";
                }

                var currentMode = app.Calculation switch
                {
                    ExcelInterop.XlCalculation.xlCalculationManual => "manual",
                    ExcelInterop.XlCalculation.xlCalculationAutomatic => "automatic",
                    _ => "semiautomatic",
                };
                return new RecalcResult(scope, currentMode);
            }
            finally
            {
                ComRelease.Release(rng, ws, wb);
            }
        }, cancellationToken);
    }

    public Task<ExcelPage<FormulaCell>> GetFormulasAsync(string workbook, string? sheet = null,
        long startIndex = 0, int maxResults = 2000, CancellationToken cancellationToken = default) =>
        ReadSpecialPage(workbook, sheet, startIndex, maxResults, false, ReadFormula, cancellationToken);

    public Task<DependencyTrace> TraceDependenciesAsync(string workbook, string sheet, string cell, bool allLevels = false, CancellationToken cancellationToken = default)
    {
        var start = CellRef.Parse(cell);
        return com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            try
            {
                ws = GetWorksheet(wb, sheet);
                var crossSheet = false;
                var truncated = false;
                var precedents = CollectLinks(ws, start, precedents: true, allLevels, ref crossSheet, ref truncated);
                var dependents = CollectLinks(ws, start, precedents: false, allLevels, ref crossSheet, ref truncated);

                string? circular = null;
                ExcelRange? circularRange = null;
                try
                {
                    circularRange = ws.CircularReference;
                    if (circularRange is not null)
                    {
                        circular = $"{sheet}!{(string)circularRange.Address[false, false]}";
                    }
                }
                catch (COMException)
                {
                    // CircularReference may fail while iteration is enabled - not fatal.
                }
                finally
                {
                    ComRelease.Release(circularRange);
                }

                return new DependencyTrace(start.Address, precedents, dependents, circular, crossSheet, truncated);
            }
            finally
            {
                ComRelease.Release(ws, wb);
            }
        }, cancellationToken);
    }

    public Task<ExcelPage<CellError>> FindErrorsAsync(string workbook, string? sheet = null,
        long startIndex = 0, int maxResults = 2000, CancellationToken cancellationToken = default) =>
        ReadSpecialPage(workbook, sheet, startIndex, maxResults, true, ReadError, cancellationToken);

    public Task<string> FillRangeAsync(string workbook, string sheet, string source, string destination, CancellationToken cancellationToken = default)
    {
        var src = RangeRef.Parse(source);
        var dst = RangeRef.Parse(destination);
        if (dst.Start.Row > src.Start.Row || dst.Start.Column > src.Start.Column ||
            dst.End.Row < src.End.Row || dst.End.Column < src.End.Column)
        {
            throw OfficeMcpException.InvalidData("диапазон назначения (destination) должен включать исходный (source): AutoFill продолжает ряд от source");
        }

        return com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            ExcelRange? srcRange = null;
            ExcelRange? dstRange = null;
            try
            {
                ws = GetWorksheet(wb, sheet);
                srcRange = ws.Range[src.Address];
                dstRange = ws.Range[dst.Address];
                srcRange.AutoFill(dstRange, ExcelInterop.XlAutoFillType.xlFillDefault);
                return (string)dstRange.Address[false, false];
            }
            finally
            {
                ComRelease.Release(dstRange, srcRange, ws, wb);
            }
        }, cancellationToken);
    }

    public Task<GoalSeekResult> GoalSeekAsync(string workbook, string sheet, string cell, double targetValue, string changingCell, CancellationToken cancellationToken = default)
    {
        var target = CellRef.Parse(cell);
        var changing = CellRef.Parse(changingCell);
        if (!double.IsFinite(targetValue))
            throw OfficeMcpException.InvalidData("цель GoalSeek должна быть конечным числом");
        return com.InvokeAsync(() =>
        {
            var app = apps.TryGetRunningApplication() ?? throw OfficeMcpException.ExcelNotRunning();
            if (app.Calculation == ExcelInterop.XlCalculation.xlCalculationManual)
                throw OfficeMcpException.InvalidData("для GoalSeek выполните excel_live_recalculate(mode=automatic)");
            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            ExcelRange? targetRange = null;
            ExcelRange? changingRange = null;
            try
            {
                ws = GetWorksheet(wb, sheet);
                targetRange = ws.Range[target.Address];
                changingRange = ws.Range[changing.Address];
                if (!(bool)targetRange.HasFormula)
                {
                    throw OfficeMcpException.InvalidData($"ячейка {target.Address} не содержит формулу: GoalSeek подбирает вход для формулы");
                }

                var success = WithAlertsSuppressed(() => targetRange.GoalSeek(targetValue, changingRange));
                if (!success) return new GoalSeekResult(false, null);
                if (changingRange.Value2 is not double value || !double.IsFinite(value))
                    throw OfficeMcpException.InvalidData("GoalSeek не вернул конечное число");
                return new GoalSeekResult(true, value);
            }
            finally
            {
                ComRelease.Release(changingRange, targetRange, ws, wb);
            }
        }, cancellationToken);
    }

    public Task<NamedRange[]> ListNamesAsync(string workbook, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            ExcelInterop.Names? names = null;
            try
            {
                names = wb.Names;
                var result = new List<NamedRange>();
                for (var i = 1; i <= names.Count; i++)
                {
                    var name = names.Item(i);
                    try
                    {
                        var raw = (string)name.Name;
                        var refersTo = (string)name.RefersTo;
                        var separator = raw.IndexOf('!');
                        result.Add(separator >= 0
                            ? new NamedRange(raw[(separator + 1)..], refersTo, raw[..separator])
                            : new NamedRange(raw, refersTo, null));
                    }
                    finally
                    {
                        ComRelease.Release(name);
                    }
                }

                return result.ToArray();
            }
            finally
            {
                ComRelease.Release(names, wb);
            }
        }, cancellationToken);

    public Task<NamedRange> DefineNameAsync(string workbook, string name, string refersTo, string? sheet = null, CancellationToken cancellationToken = default)
    {
        ExcelName.Validate(name);
        var reference = ExcelName.NormalizeRefersTo(refersTo);
        return com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            ExcelInterop.Names? names = null;
            try
            {
                if (sheet is not null)
                {
                    ComRelease.Release(GetWorksheet(wb, sheet));
                }

                var fullName = sheet is null ? name : $"{sheet}!{name}";
                names = wb.Names;
                ComRelease.Release(names.Add(Name: fullName, RefersTo: reference));
                return new NamedRange(name, reference, sheet);
            }
            finally
            {
                ComRelease.Release(names, wb);
            }
        }, cancellationToken);
    }

    public Task DeleteNameAsync(string workbook, string name, string? sheet = null, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            ExcelInterop.Names? names = null;
            ExcelInterop.Name? target = null;
            try
            {
                var fullName = sheet is null ? name : $"{sheet}!{name}";
                names = wb.Names;
                try
                {
                    target = names.Item(fullName);
                }
                catch (COMException)
                {
                    throw OfficeMcpException.NameNotFound(fullName);
                }

                target.Delete();
            }
            finally
            {
                ComRelease.Release(target, names, wb);
            }
        }, cancellationToken);

    private static List<ExcelWorksheet> GetWorksheets(ExcelWorkbook workbook, string? sheet)
    {
        if (sheet is not null)
        {
            return [GetWorksheet(workbook, sheet)];
        }

        var sheets = workbook.Worksheets;
        try
        {
            return ComCollection.Acquire(sheets.Count, i => (ExcelWorksheet)sheets[i], static ws => ComRelease.Release(ws));
        }
        finally
        {
            ComRelease.Release(sheets);
        }
    }

    /// <summary>
    /// Collects precedent/dependent links as individual cell addresses. Direct mode returns
    /// links of the start cell; allLevels walks the graph (same-sheet links only) with a safety cap.
    /// </summary>
    private static string[] CollectLinks(ExcelWorksheet ws, CellRef start, bool precedents, bool allLevels, ref bool crossSheet, ref bool truncated)
    {
        var results = new List<string>();
        var sheet = ws.Name;
        var visited = new HashSet<(string Sheet, CellRef Cell)> { (sheet, start) };
        var queue = new Queue<CellRef>();
        queue.Enqueue(start);

        while (queue.TryDequeue(out var current))
        {
            ExcelRange? cell = null;
            ExcelRange? links = null;
            ExcelInterop.Areas? areas = null;
            try
            {
                cell = ws.Range[current.Address];
                if (current == start && precedents && cell.HasFormula is true)
                    crossSheet = FormulaText(cell).Contains('!');

                try
                {
                    links = precedents ? cell.DirectPrecedents : cell.DirectDependents;
                }
                catch (COMException ex) when (ex.HResult == unchecked((int)0x800A03EC))
                {
                    continue; // Excel signals no direct links on this sheet.
                }

                areas = links.Areas;
                var count = areas.Count;
                for (int i = 1; i <= count; i++)
                {
                    var area = areas[i];
                    ExcelWorksheet? owner = null;
                    try
                    {
                        owner = area.Worksheet;
                        var name = owner.Name;
                        if (!StringComparer.OrdinalIgnoreCase.Equals(sheet, name)) continue;
                        var bounds = RangeBounds(area);
                        for (int row = bounds.Start.Row; row <= bounds.End.Row; row++)
                        for (int col = bounds.Start.Column; col <= bounds.End.Column; col++)
                        {
                            var position = new CellRef(row, col);
                            if (!visited.Add((name, position))) continue;
                            if (results.Count == MaxTraceCells)
                            {
                                truncated = true;
                                return results.ToArray();
                            }
                            results.Add(position.Address);
                            if (allLevels) queue.Enqueue(position);
                        }
                    }
                    finally { ComRelease.Release(owner, area); }
                }
            }
            finally { ComRelease.Release(areas, links, cell); }
        }
        return results.ToArray();
    }

    private static object? ConvertScalar(object? raw)
    {
        if (raw is int code)
        {
            // Errors arrive either as plain CVErr codes (2007) or HRESULT-style
            // ints (0x800A0000 + code); normalize to the plain form.
            var normalized = code is >= -2146826288 and <= -2146826238
                ? code - unchecked((int)0x800A0000)
                : code;
            if (ErrorTexts.TryGetValue(normalized, out var error))
            {
                return error;
            }
        }

        return raw;
    }

    private static object? ConvertEvalResult(object? raw)
    {
        if (raw is object[,] array)
        {
            var rows = array.GetLength(0);
            var columns = array.GetLength(1);
            var grid = new object?[rows][];
            for (var r = 0; r < rows; r++)
            {
                grid[r] = new object?[columns];
                for (var c = 0; c < columns; c++)
                {
                    grid[r][c] = ConvertScalar(array[r + 1, c + 1]);
                }
            }

            return grid;
        }

        return ConvertScalar(raw);
    }
}
