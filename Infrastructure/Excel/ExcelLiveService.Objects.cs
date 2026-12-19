using System.Reflection;
using System.Text.Json;
using OfficeDotNetMCP.Infrastructure.Com;
using OfficeDotNetMCP.Infrastructure.Office;
using ExcelInterop = Microsoft.Office.Interop.Excel;
using ExcelRange = Microsoft.Office.Interop.Excel.Range;
using ExcelWorksheet = Microsoft.Office.Interop.Excel.Worksheet;

namespace OfficeDotNetMCP.Infrastructure.Excel;

/// <summary>
/// Stage 3.5: objects in live mode - tables (ListObjects), comments (notes) and hyperlinks.
/// Table names are always ASCII ("Table{n}") because a ru-RU Excel auto-generates Cyrillic
/// names that other tools cannot reference.
/// </summary>
public sealed partial class ExcelLiveService
{
    public Task<TableInfo> CreateTableAsync(string workbook, string sheet, string range, string? name = null, bool hasHeader = true, string? style = null, CancellationToken cancellationToken = default)
    {
        var bounds = RangeRef.Parse(range);
        var styleName = style ?? "TableStyleMedium2";
        ValidateLiveTableStyle(styleName);
        if (name is not null)
        {
            ExcelName.Validate(name);
        }

        return com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            ExcelRange? rng = null;
            ExcelInterop.ListObjects? listObjects = null;
            ExcelInterop.ListObject? table = null;
            try
            {
                ws = GetWorksheet(wb, sheet);
                var taken = CollectLiveTableNames(wb);
                var tableName = name ?? GenerateFreeName(taken, "Table");
                if (taken.Contains(tableName))
                {
                    throw OfficeMcpException.InvalidName(tableName, "имя уже занято таблицей или именем диапазона");
                }

                rng = ws.Range[bounds.Address];
                listObjects = ws.ListObjects;
                table = listObjects.Add(ExcelInterop.XlListObjectSourceType.xlSrcRange, rng, Missing.Value,
                    hasHeader ? ExcelInterop.XlYesNoGuess.xlYes : ExcelInterop.XlYesNoGuess.xlNo, Missing.Value);
                table.Name = tableName;
                table.TableStyle = styleName;
                if (!hasHeader)
                {
                    // Localized Excel generates localized headers ('Столбец1'); normalize to ASCII.
                    var listColumns = table.ListColumns;
                    try
                    {
                        for (var i = 1; i <= listColumns.Count; i++)
                        {
                            var column = listColumns[i];
                            try
                            {
                                column.Name = $"Column{i}";
                            }
                            finally
                            {
                                ComRelease.Release(column);
                            }
                        }
                    }
                    finally
                    {
                        ComRelease.Release(listColumns);
                    }
                }

                return DescribeLiveTable(ws.Name, table);
            }
            finally
            {
                ComRelease.Release(table, listObjects, rng, ws, wb);
            }
        }, cancellationToken);
    }

    public Task<TableInfo[]> ListTablesAsync(string workbook, string? sheet = null, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            var worksheets = GetWorksheets(wb, sheet);
            try
            {
                var result = new List<TableInfo>();
                foreach (var ws in worksheets)
                {
                    var listObjects = ws.ListObjects;
                    try
                    {
                        for (var i = 1; i <= listObjects.Count; i++)
                        {
                            var table = listObjects[i];
                            try
                            {
                                result.Add(DescribeLiveTable(ws.Name, table));
                            }
                            finally
                            {
                                ComRelease.Release(table);
                            }
                        }
                    }
                    finally
                    {
                        ComRelease.Release(listObjects);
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

    public Task<TableInfo> AddTableRowAsync(string workbook, string table, JsonElement[]? values = null, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            ExcelInterop.ListObject? lo = null;
            ExcelInterop.ListColumns? columns = null;
            ExcelInterop.ListRows? rows = null;
            ExcelInterop.ListRow? row = null;
            ExcelRange? rowRange = null;
            var mutated = false;
            try
            {
                (ws, lo) = FindLiveTable(wb, table);
                columns = lo.ListColumns;
                if (values is not null && values.Length != columns.Count)
                {
                    throw OfficeMcpException.InvalidData($"ожидается {columns.Count} значений (по числу столбцов таблицы), получено {values.Length}");
                }

                // Convert/validate every value before rows.Add so a bad value kind never leaves a stray row.
                var grid = values is not null ? JsonCell.ToGrid([values]) : null;

                rows = lo.ListRows;
                row = rows.Add(Missing.Value);
                mutated = true;
                if (grid is not null)
                {
                    rowRange = row.Range;
                    rowRange.Value2 = grid;
                }

                return DescribeLiveTable(ws.Name, lo);
            }
            catch (Exception ex) when (mutated && ex is not OfficeMcpException)
            {
                throw UncertainMutation("добавление строки таблицы", ex);
            }
            finally
            {
                ComRelease.Release(rowRange, row, rows, columns, lo, ws, wb);
            }
        }, cancellationToken);

    public Task<bool> SetCommentAsync(string workbook, string sheet, string cell, string? text, string? author = null, CancellationToken cancellationToken = default)
    {
        var cellRef = CellRef.Parse(cell);
        return com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            ExcelRange? rng = null;
            ExcelInterop.Comment? comment = null;
            try
            {
                ws = GetWorksheet(wb, sheet);
                rng = ws.Range[cellRef.Address];
                comment = rng.Comment;
                if (string.IsNullOrEmpty(text))
                {
                    comment?.Delete();
                    return false;
                }

                if (comment is not null)
                {
                    comment.Text(text, Missing.Value, Missing.Value);
                    return true;
                }

                // Comment.Author is read-only; the author comes from Application.UserName.
                var app = apps.TryGetRunningApplication()!;
                var oldUserName = app.UserName;
                var changeAuthor = !string.IsNullOrEmpty(author) && !string.Equals(author, oldUserName, StringComparison.Ordinal);
                if (changeAuthor)
                {
                    app.UserName = author!;
                }

                try
                {
                    var added = rng.AddComment(text);
                    ComRelease.Release(added);
                }
                finally
                {
                    if (changeAuthor)
                    {
                        app.UserName = oldUserName;
                    }
                }

                return true;
            }
            finally
            {
                ComRelease.Release(comment, rng, ws, wb);
            }
        }, cancellationToken);
    }

    public Task<CommentInfo[]> GetCommentsAsync(string workbook, string? sheet = null, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            var worksheets = GetWorksheets(wb, sheet);
            try
            {
                var result = new List<CommentInfo>();
                foreach (var ws in worksheets)
                {
                    var comments = ws.Comments;
                    try
                    {
                        for (var i = 1; i <= comments.Count; i++)
                        {
                            var comment = comments[i];
                            ExcelRange? parent = null;
                            try
                            {
                                parent = (ExcelRange)comment.Parent;
                                var address = (string)parent.Address[false, false];
                                result.Add(new CommentInfo(ws.Name, address, comment.Author, comment.Text()));
                            }
                            finally
                            {
                                ComRelease.Release(parent, comment);
                            }
                        }
                    }
                    finally
                    {
                        ComRelease.Release(comments);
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

    public Task<bool> SetHyperlinkAsync(string workbook, string sheet, string cell, string? url, string? display = null, string? tooltip = null, CancellationToken cancellationToken = default)
    {
        var cellRef = CellRef.Parse(cell);
        string? location = null;
        if (!string.IsNullOrEmpty(url))
        {
            if (url.StartsWith('#'))
            {
                location = url[1..];
                if (location.Length == 0)
                {
                    throw OfficeMcpException.InvalidData("внутренняя ссылка '#' не содержит адреса");
                }
            }
            else if (!Uri.TryCreate(url, UriKind.Absolute, out _))
            {
                throw OfficeMcpException.InvalidData($"некорректный URL: '{url}'");
            }
        }

        return com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            ExcelRange? rng = null;
            ExcelInterop.Hyperlinks? hyperlinks = null;
            try
            {
                ws = GetWorksheet(wb, sheet);
                rng = ws.Range[cellRef.Address];
                if (string.IsNullOrEmpty(url))
                {
                    var existing = rng.Hyperlinks;
                    try
                    {
                        existing.Delete();
                    }
                    finally
                    {
                        ComRelease.Release(existing);
                    }

                    return false;
                }

                hyperlinks = ws.Hyperlinks;
                var added = hyperlinks.Add(rng, location is null ? url : string.Empty,
                    location ?? (object)Missing.Value,
                    tooltip ?? (object)Missing.Value,
                    display ?? (object)Missing.Value);
                ComRelease.Release(added);
                return true;
            }
            finally
            {
                ComRelease.Release(hyperlinks, rng, ws, wb);
            }
        }, cancellationToken);
    }

    private static void ValidateLiveTableStyle(string style)
    {
        if (!System.Text.RegularExpressions.Regex.IsMatch(style, "^TableStyle(Light|Medium|Dark)\\d+$"))
        {
            throw OfficeMcpException.InvalidData($"неизвестный стиль таблицы '{style}' (ожидается TableStyleLight/Medium/Dark + номер)");
        }
    }

    private static HashSet<string> CollectLiveTableNames(ExcelInterop.Workbook wb)
    {
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var worksheets = GetWorksheets(wb, null);
        try
        {
            foreach (var ws in worksheets)
            {
                var listObjects = ws.ListObjects;
                try
                {
                    for (var i = 1; i <= listObjects.Count; i++)
                    {
                        var table = listObjects[i];
                        try
                        {
                            names.Add(table.Name);
                        }
                        finally
                        {
                            ComRelease.Release(table);
                        }
                    }
                }
                finally
                {
                    ComRelease.Release(listObjects);
                }
            }
        }
        finally
        {
            ComRelease.Release(worksheets.ToArray());
        }

        var definedNames = wb.Names;
        try
        {
            for (var i = 1; i <= definedNames.Count; i++)
            {
                var definedName = definedNames.Item(i);
                try
                {
                    names.Add(definedName.Name);
                }
                finally
                {
                    ComRelease.Release(definedName);
                }
            }
        }
        finally
        {
            ComRelease.Release(definedNames);
        }

        return names;
    }

    private static string GenerateFreeName(HashSet<string> taken, string prefix)
    {
        for (var i = 1; ; i++)
        {
            var candidate = $"{prefix}{i}";
            if (!taken.Contains(candidate))
            {
                return candidate;
            }
        }
    }

    private static (ExcelWorksheet Ws, ExcelInterop.ListObject Table) FindLiveTable(ExcelInterop.Workbook wb, string name)
    {
        var worksheets = GetWorksheets(wb, null);
        foreach (var ws in worksheets)
        {
            var listObjects = ws.ListObjects;
            try
            {
                for (var i = 1; i <= listObjects.Count; i++)
                {
                    var table = listObjects[i];
                    if (string.Equals(table.Name, name, StringComparison.OrdinalIgnoreCase))
                    {
                        foreach (var other in worksheets)
                        {
                            if (!ReferenceEquals(other, ws))
                            {
                                ComRelease.Release(other);
                            }
                        }

                        return (ws, table);
                    }

                    ComRelease.Release(table);
                }
            }
            finally
            {
                ComRelease.Release(listObjects);
            }

            ComRelease.Release(ws);
        }

        throw OfficeMcpException.InvalidData($"таблица '{name}' не найдена в книге");
    }

    private static TableInfo DescribeLiveTable(string sheet, ExcelInterop.ListObject table)
    {
        var range = table.Range;
        var columns = table.ListColumns;
        try
        {
            var address = (string)range.Address[false, false];
            var columnNames = new string[columns.Count];
            for (var i = 1; i <= columns.Count; i++)
            {
                var column = columns[i];
                try
                {
                    columnNames[i - 1] = column.Name;
                }
                finally
                {
                    ComRelease.Release(column);
                }
            }

            // Imported ListObjects can have no table style. The COM property
            // is a variant and can also contain a name instead of a style RCW.
            object? tableStyle = table.TableStyle;
            try
            {
                string? style = tableStyle is ExcelInterop.TableStyle named ? named.Name : tableStyle as string;
                return new TableInfo(sheet, table.Name, address, columnNames, style);
            }
            finally
            {
                ComRelease.Release(tableStyle);
            }
        }
        finally
        {
            ComRelease.Release(columns, range);
        }
    }
}
