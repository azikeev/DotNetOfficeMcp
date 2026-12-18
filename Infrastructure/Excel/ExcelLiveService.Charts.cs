using System.Reflection;
using Microsoft.Office.Core;
using OfficeDotNetMCP.Infrastructure.Com;
using OfficeDotNetMCP.Infrastructure.Io;
using OfficeDotNetMCP.Infrastructure.Office;
using ExcelInterop = Microsoft.Office.Interop.Excel;
using ExcelRange = Microsoft.Office.Interop.Excel.Range;
using ExcelWorksheet = Microsoft.Office.Interop.Excel.Worksheet;

namespace OfficeDotNetMCP.Infrastructure.Excel;

/// <summary>
/// Stage 3.5: charts, images and pivot tables - live mode only. File mode does not produce
/// the binary chart/image/pivot parts; use these tools on a workbook open in Excel.
/// </summary>
public sealed partial class ExcelLiveService
{
    public Task<ChartInfo> CreateChartAsync(string workbook, string sheet, string range, string type, string? cell = null, double width = 360, double height = 240, string? title = null, CancellationToken cancellationToken = default)
    {
        var chartType = ParseChartType(type);
        var bounds = RangeRef.Parse(range);
        if (width <= 0 || height <= 0)
        {
            throw OfficeMcpException.InvalidData("ширина и высота диаграммы должны быть положительными");
        }

        CellRef? anchorCell = cell is null ? null : CellRef.Parse(cell);
        return com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            ExcelRange? src = null;
            ExcelRange? anchor = null;
            ExcelInterop.ChartObjects? chartObjects = null;
            ExcelInterop.ChartObject? chartObject = null;
            ExcelInterop.Chart? chart = null;
            try
            {
                ws = GetWorksheet(wb, sheet);
                src = ws.Range[bounds.Address];
                double left;
                double top;
                if (anchorCell is not null)
                {
                    anchor = ws.Range[anchorCell.Value.Address];
                    left = (double)anchor.Left;
                    top = (double)anchor.Top;
                }
                else
                {
                    left = (double)src.Left + (double)src.Width + 12;
                    top = (double)src.Top;
                }

                chartObjects = (ExcelInterop.ChartObjects)ws.ChartObjects(Missing.Value);
                chartObject = chartObjects.Add(left, top, width, height);
                chart = chartObject.Chart;
                chart.SetSourceData(src, Missing.Value);
                chart.ChartType = chartType;
                if (!string.IsNullOrEmpty(title))
                {
                    chart.HasTitle = true;
                    var chartTitle = chart.ChartTitle;
                    try
                    {
                        chartTitle.Text = title;
                    }
                    finally
                    {
                        ComRelease.Release(chartTitle);
                    }
                }

                return DescribeChart(ws.Name, chartObject, chart);
            }
            finally
            {
                ComRelease.Release(chart, chartObject, chartObjects, anchor, src, ws, wb);
            }
        }, cancellationToken);
    }

    public Task<ChartInfo[]> ListChartsAsync(string workbook, string? sheet = null, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            var worksheets = GetWorksheets(wb, sheet);
            try
            {
                var result = new List<ChartInfo>();
                foreach (var ws in worksheets)
                {
                    var chartObjects = (ExcelInterop.ChartObjects)ws.ChartObjects(Missing.Value);
                    try
                    {
                        for (var i = 1; i <= chartObjects.Count; i++)
                        {
                            var chartObject = (ExcelInterop.ChartObject)chartObjects.Item(i);
                            ExcelInterop.Chart? chart = null;
                            try
                            {
                                chart = chartObject.Chart;
                                result.Add(DescribeChart(ws.Name, chartObject, chart));
                            }
                            finally
                            {
                                ComRelease.Release(chart, chartObject);
                            }
                        }
                    }
                    finally
                    {
                        ComRelease.Release(chartObjects);
                    }
                }

                return result.ToArray();
            }
            finally
            {
                ComRelease.Release(worksheets.ToArray());
                ComRelease.Release(wb);
            }
        }, cancellationToken);

    public Task<string> ExportChartAsync(string workbook, string name, string path, string format = "png", CancellationToken cancellationToken = default)
    {
        var fmt = format?.ToLowerInvariant();
        var extension = Path.GetExtension(path).ToLowerInvariant();
        var valid = fmt switch
        {
            "png" => extension == ".png",
            "jpg" => extension is ".jpg" or ".jpeg",
            "gif" => extension == ".gif",
            _ => throw OfficeMcpException.InvalidData($"неизвестный формат '{format}' (ожидается png/jpg/gif)"),
        };
        if (!valid)
        {
            throw OfficeMcpException.InvalidData($"расширение файла '{extension}' не соответствует формату '{fmt}'");
        }

        var full = paths.ValidateFilePath(path);
        if (File.Exists(full))
        {
            throw OfficeMcpException.FileAlreadyExists(full);
        }

        return com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            var worksheets = GetWorksheets(wb, null);
            try
            {
                foreach (var ws in worksheets)
                {
                    var chartObjects = (ExcelInterop.ChartObjects)ws.ChartObjects(Missing.Value);
                    try
                    {
                        for (var i = 1; i <= chartObjects.Count; i++)
                        {
                            var chartObject = (ExcelInterop.ChartObject)chartObjects.Item(i);
                            try
                            {
                                if (!string.Equals(chartObject.Name, name, StringComparison.OrdinalIgnoreCase))
                                {
                                    continue;
                                }

                                var chart = chartObject.Chart;
                                try
                                {
                                    AtomicFile.CreateExport(full, tmp =>
                                    {
                                        if (!chart.Export(tmp, fmt.ToUpperInvariant(), Missing.Value))
                                        {
                                            throw OfficeMcpException.InvalidData($"не удалось экспортировать диаграмму '{name}'");
                                        }
                                    });
                                    return full;
                                }
                                finally
                                {
                                    ComRelease.Release(chart);
                                }
                            }
                            finally
                            {
                                ComRelease.Release(chartObject);
                            }
                        }
                    }
                    finally
                    {
                        ComRelease.Release(chartObjects);
                    }
                }

                throw OfficeMcpException.InvalidData($"диаграмма '{name}' не найдена в книге");
            }
            finally
            {
                ComRelease.Release(worksheets.ToArray());
                ComRelease.Release(wb);
            }
        }, cancellationToken);
    }

    public Task<string> InsertImageAsync(string workbook, string sheet, string imagePath, string cell, double? width = null, double? height = null, CancellationToken cancellationToken = default)
    {
        var full = paths.ValidateExistingFile(imagePath);
        var extension = Path.GetExtension(full).ToLowerInvariant();
        if (extension is not (".png" or ".jpg" or ".jpeg" or ".gif" or ".bmp"))
        {
            throw OfficeMcpException.InvalidData($"неподдерживаемый формат изображения '{extension}' (ожидается png/jpg/gif/bmp)");
        }

        if (width is <= 0 || height is <= 0)
        {
            throw OfficeMcpException.InvalidData("ширина и высота изображения должны быть положительными");
        }

        var cellRef = CellRef.Parse(cell);
        return com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            ExcelRange? anchor = null;
            ExcelInterop.Shapes? shapes = null;
            ExcelInterop.Shape? shape = null;
            try
            {
                ws = GetWorksheet(wb, sheet);
                anchor = ws.Range[cellRef.Address];
                shapes = ws.Shapes;
                // -1 keeps the picture's native size.
                shape = shapes.AddPicture(full, MsoTriState.msoFalse, MsoTriState.msoCTrue,
                    (float)(double)anchor.Left, (float)(double)anchor.Top,
                    (float)(width ?? -1), (float)(height ?? -1));
                return shape.Name;
            }
            finally
            {
                ComRelease.Release(shape, shapes, anchor, ws, wb);
            }
        }, cancellationToken);
    }

    public Task<PivotInfo> CreatePivotAsync(string workbook, string sourceSheet, string sourceRange, string destSheet, string destCell, string? name = null, string[]? rows = null, string[]? columns = null, PivotValueSpec[]? values = null, string[]? filters = null, CancellationToken cancellationToken = default)
    {
        var bounds = RangeRef.Parse(sourceRange);
        if (bounds.RowCount < 2)
        {
            throw OfficeMcpException.InvalidRange(sourceRange, "источник сводной таблицы должен содержать строку заголовков и хотя бы одну строку данных");
        }

        var fieldCount = (rows?.Length ?? 0) + (columns?.Length ?? 0) + (values?.Length ?? 0) + (filters?.Length ?? 0);
        if (fieldCount == 0)
        {
            throw OfficeMcpException.InvalidData("не указано ни одного поля сводной таблицы (rows/columns/values/filters)");
        }

        if (name is not null)
        {
            ExcelName.ValidatePivot(name);
        }

        var aggregations = (values ?? []).Select(v => (v.Field, Function: ParseAggregation(v.Function))).ToArray();
        var destRef = CellRef.Parse(destCell);
        return com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? srcWs = null;
            ExcelRange? src = null;
            ExcelRange? headerRange = null;
            ExcelWorksheet? destWs = null;
            ExcelRange? dest = null;
            ExcelInterop.PivotCaches? pivotCaches = null;
            ExcelInterop.PivotCache? cache = null;
            ExcelInterop.PivotTable? pivot = null;
            ExcelRange? pivotRange = null;
            try
            {
                srcWs = GetWorksheet(wb, sourceSheet);
                src = srcWs.Range[bounds.Address];
                headerRange = src.Resize[1, bounds.ColumnCount];
                var fields = ReadHeaderFields(headerRange.Value2, bounds.ColumnCount);
                ValidatePivotFields(fields, rows);
                ValidatePivotFields(fields, columns);
                ValidatePivotFields(fields, aggregations.Select(a => a.Field));
                ValidatePivotFields(fields, filters);

                destWs = GetWorksheet(wb, destSheet);
                dest = destWs.Range[destRef.Address];
                var taken = CollectPivotNames(wb);
                var pivotName = name ?? GenerateFreeName(taken, "PivotTable");
                if (taken.Contains(pivotName))
                {
                    throw OfficeMcpException.InvalidName(pivotName, "имя уже занято сводной таблицей");
                }

                pivotCaches = wb.PivotCaches();
                cache = pivotCaches.Create(ExcelInterop.XlPivotTableSourceType.xlDatabase, src, Missing.Value);
                pivot = cache.CreatePivotTable(dest, pivotName, Missing.Value, Missing.Value);
                AssignPivotFields(pivot, rows, ExcelInterop.XlPivotFieldOrientation.xlRowField);
                AssignPivotFields(pivot, columns, ExcelInterop.XlPivotFieldOrientation.xlColumnField);
                AssignPivotFields(pivot, filters, ExcelInterop.XlPivotFieldOrientation.xlPageField);
                foreach (var (field, function) in aggregations)
                {
                    var pivotField = (ExcelInterop.PivotField)pivot.PivotFields(field);
                    try
                    {
                        pivotField.Orientation = ExcelInterop.XlPivotFieldOrientation.xlDataField;
                        pivotField.Function = function;
                    }
                    finally
                    {
                        ComRelease.Release(pivotField);
                    }
                }

                pivotRange = pivot.TableRange1;
                var address = (string)pivotRange.Address[false, false];
                return new PivotInfo(destWs.Name, pivotName, address);
            }
            finally
            {
                ComRelease.Release(pivotRange, pivot, cache, pivotCaches, dest, destWs, headerRange, src, srcWs, wb);
            }
        }, cancellationToken);
    }

    public Task<int> RefreshPivotAsync(string workbook, string? name = null, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            var worksheets = GetWorksheets(wb, null);
            try
            {
                var refreshed = 0;
                foreach (var ws in worksheets)
                {
                    var pivots = (ExcelInterop.PivotTables)ws.PivotTables(Missing.Value);
                    try
                    {
                        for (var i = 1; i <= pivots.Count; i++)
                        {
                            var pivot = pivots.Item(i);
                            try
                            {
                                if (name is null || string.Equals(pivot.Name, name, StringComparison.OrdinalIgnoreCase))
                                {
                                    pivot.RefreshTable();
                                    refreshed++;
                                }
                            }
                            finally
                            {
                                ComRelease.Release(pivot);
                            }
                        }
                    }
                    finally
                    {
                        ComRelease.Release(pivots);
                    }
                }

                if (name is not null && refreshed == 0)
                {
                    throw OfficeMcpException.InvalidData($"сводная таблица '{name}' не найдена в книге");
                }

                return refreshed;
            }
            finally
            {
                ComRelease.Release(worksheets.ToArray());
                ComRelease.Release(wb);
            }
        }, cancellationToken);

    private static ExcelInterop.XlChartType ParseChartType(string type) => type?.ToLowerInvariant() switch
    {
        "column" => ExcelInterop.XlChartType.xlColumnClustered,
        "column_stacked" => ExcelInterop.XlChartType.xlColumnStacked,
        "bar" => ExcelInterop.XlChartType.xlBarClustered,
        "line" => ExcelInterop.XlChartType.xlLine,
        "line_markers" => ExcelInterop.XlChartType.xlLineMarkers,
        "pie" => ExcelInterop.XlChartType.xlPie,
        "area" => ExcelInterop.XlChartType.xlArea,
        "scatter" => ExcelInterop.XlChartType.xlXYScatter,
        _ => throw OfficeMcpException.InvalidData($"неизвестный тип диаграммы '{type}' (column/column_stacked/bar/line/line_markers/pie/area/scatter)"),
    };

    private static string ChartTypeToken(ExcelInterop.XlChartType type) => type switch
    {
        ExcelInterop.XlChartType.xlColumnClustered => "column",
        ExcelInterop.XlChartType.xlColumnStacked => "column_stacked",
        ExcelInterop.XlChartType.xlBarClustered => "bar",
        ExcelInterop.XlChartType.xlLine => "line",
        ExcelInterop.XlChartType.xlLineMarkers => "line_markers",
        ExcelInterop.XlChartType.xlPie => "pie",
        ExcelInterop.XlChartType.xlArea => "area",
        ExcelInterop.XlChartType.xlXYScatter => "scatter",
        _ => type.ToString(),
    };

    private static ChartInfo DescribeChart(string sheet, ExcelInterop.ChartObject chartObject, ExcelInterop.Chart chart)
    {
        var series = (ExcelInterop.SeriesCollection)chart.SeriesCollection(Missing.Value);
        ExcelRange? topLeft = null;
        try
        {
            topLeft = chartObject.TopLeftCell;
            var address = (string)topLeft.Address[false, false];
            return new ChartInfo(sheet, chartObject.Name, ChartTypeToken(chart.ChartType), series.Count, address);
        }
        finally
        {
            ComRelease.Release(topLeft, series);
        }
    }

    private static ExcelInterop.XlConsolidationFunction ParseAggregation(string function) => function?.ToLowerInvariant() switch
    {
        "sum" => ExcelInterop.XlConsolidationFunction.xlSum,
        "count" => ExcelInterop.XlConsolidationFunction.xlCount,
        "average" => ExcelInterop.XlConsolidationFunction.xlAverage,
        "min" => ExcelInterop.XlConsolidationFunction.xlMin,
        "max" => ExcelInterop.XlConsolidationFunction.xlMax,
        _ => throw OfficeMcpException.InvalidData($"неизвестная агрегация '{function}' (sum/count/average/min/max)"),
    };

    private static HashSet<string> ReadHeaderFields(object? value2, int columnCount)
    {
        var fields = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        if (value2 is object[,] grid)
        {
            for (var c = 1; c <= columnCount; c++)
            {
                if (grid[1, c] is { } cellValue)
                {
                    fields.Add(Convert.ToString(cellValue, System.Globalization.CultureInfo.InvariantCulture) ?? string.Empty);
                }
            }
        }
        else if (value2 is { } scalar)
        {
            fields.Add(Convert.ToString(scalar, System.Globalization.CultureInfo.InvariantCulture) ?? string.Empty);
        }

        fields.Remove(string.Empty);
        return fields;
    }

    private static void ValidatePivotFields(HashSet<string> fields, IEnumerable<string>? requested)
    {
        foreach (var field in requested ?? [])
        {
            if (!fields.Contains(field))
            {
                throw OfficeMcpException.InvalidData($"поле '{field}' не найдено в заголовках источника сводной таблицы");
            }
        }
    }

    private static void AssignPivotFields(ExcelInterop.PivotTable pivot, string[]? fields, ExcelInterop.XlPivotFieldOrientation orientation)
    {
        var position = 1;
        foreach (var field in fields ?? [])
        {
            var pivotField = (ExcelInterop.PivotField)pivot.PivotFields(field);
            try
            {
                pivotField.Orientation = orientation;
                pivotField.Position = position++;
            }
            finally
            {
                ComRelease.Release(pivotField);
            }
        }
    }

    private static HashSet<string> CollectPivotNames(ExcelInterop.Workbook wb)
    {
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var worksheets = GetWorksheets(wb, null);
        try
        {
            foreach (var ws in worksheets)
            {
                var pivots = (ExcelInterop.PivotTables)ws.PivotTables(Missing.Value);
                try
                {
                    for (var i = 1; i <= pivots.Count; i++)
                    {
                        var pivot = pivots.Item(i);
                        try
                        {
                            names.Add(pivot.Name);
                        }
                        finally
                        {
                            ComRelease.Release(pivot);
                        }
                    }
                }
                finally
                {
                    ComRelease.Release(pivots);
                }
            }
        }
        finally
        {
            ComRelease.Release(worksheets.ToArray());
        }

        return names;
    }
}
