using OfficeDotNetMCP.Infrastructure.Com;
using OfficeDotNetMCP.Infrastructure.Office;
using ExcelInterop = Microsoft.Office.Interop.Excel;
using ExcelRange = Microsoft.Office.Interop.Excel.Range;
using ExcelWorksheet = Microsoft.Office.Interop.Excel.Worksheet;
using static OfficeDotNetMCP.Infrastructure.Excel.CellText;

namespace OfficeDotNetMCP.Infrastructure.Excel;

/// <summary>
/// Stage 3.3: data operations in live mode. Find/replace use Range.Find/FindNext; copy/paste
/// use the clipboard transiently (cleared afterwards); sort/filter/remove-duplicates are live-only.
/// </summary>
public sealed partial class ExcelLiveService
{
    private const int MaxFindResults = 1000;
    internal const int MaxPreparedLiveEdits = 10_000;

    public Task<FindResult> FindAsync(string workbook, string? sheet, string query, string lookIn = "values", bool matchCase = false, bool matchEntireCell = false, CancellationToken cancellationToken = default)
    {
        if (string.IsNullOrEmpty(query))
        {
            throw OfficeMcpException.InvalidData("строка поиска пуста");
        }

        var inFormulas = ParseLookIn(lookIn);
        return com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            var worksheets = GetWorksheets(wb, sheet);
            try
            {
                var matches = new List<FindMatch>();
                foreach (var ws in worksheets)
                {
                    foreach (var address in FindAddresses(ws, query, inFormulas, matchCase, matchEntireCell, MaxFindResults + 1 - matches.Count))
                    {
                        if (matches.Count == MaxFindResults) return new FindResult(matches.ToArray(), true);
                        ExcelRange? cell = null;
                        try
                        {
                            cell = ws.Range[address];
                            var value = ConvertScalar(cell.Value2);
                            var formula = cell.HasFormula is true ? cell.Formula as string : null;
                            matches.Add(new FindMatch(ws.Name, address, value, formula));
                        }
                        finally
                        {
                            ComRelease.Release(cell);
                        }
                    }
                }

                return new FindResult(matches.ToArray(), false);
            }
            finally
            {
                ComRelease.Release(worksheets.ToArray());
                ComRelease.Release(wb);
            }
        }, cancellationToken);
    }

    private enum FormulaMode { Scalar, LegacyArray, Dynamic, Skip }

    private static FormulaMode ReplacementMode(ExcelRange cell, string address, bool inFormulas)
    {
        var hasArray = cell.HasArray is true;
        bool spill;
        try
        {
            spill = cell.HasSpill is true;
            // A one-cell dynamic formula (e.g. SEQUENCE(1)) need not be spilling
            // yet. Writing it via Formula would prevent a replacement from spilling.
            // Legacy CSE arrays also have SavedAsArray, but report HasArray.
            if (!spill && !hasArray && inFormulas && cell.HasFormula is true && cell.SavedAsArray is true)
                return FormulaMode.Dynamic;
        }
        catch (System.Runtime.InteropServices.COMException ex) when
            (ex.HResult is unchecked((int)0x80020003) or unchecked((int)0x80020006))
        {
            // Excel versions without dynamic arrays expose neither HasSpill nor Formula2.
            return hasArray ? CheckLegacyArray(cell, address) : FormulaMode.Scalar;
        }
        if (spill)
        {
            var parent = cell.SpillParent;
            try
            {
                if (parent.Row != cell.Row || parent.Column != cell.Column)
                {
                    if (inFormulas) return FormulaMode.Skip; // Only the anchor owns the expression.
                    throw OfficeMcpException.InvalidData(
                        $"ячейка {address} содержит результат динамического массива; измените ведущую ячейку");
                }
            }
            finally
            {
                ComRelease.Release(parent);
            }
        }

        if (spill) return FormulaMode.Dynamic;
        return hasArray ? CheckLegacyArray(cell, address) : FormulaMode.Scalar;
    }

    private static FormulaMode CheckLegacyArray(ExcelRange cell, string address)
    {
        var array = cell.CurrentArray;
        try
        {
            if (Convert.ToDouble(array.CountLarge) != 1)
            {
                throw OfficeMcpException.InvalidData(
                    $"ячейка {address} входит в массив {array.Address[false, false]}; измените массив целиком");
            }
            return FormulaMode.LegacyArray;
        }
        finally
        {
            ComRelease.Release(array);
        }
    }

    public Task<ReplaceResult> ReplaceAsync(string workbook, string? sheet, string find, string replacement, string lookIn = "formulas", bool matchCase = false, bool matchEntireCell = false, CancellationToken cancellationToken = default)
    {
        if (string.IsNullOrEmpty(find))
        {
            throw OfficeMcpException.InvalidData("строка поиска пуста");
        }

        var inFormulas = ParseLookIn(lookIn);
        var comparison = matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
        return com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            var worksheets = GetWorksheets(wb, sheet);
            try
            {
                // Validate every array match before writing anything. Excel can otherwise open
                // a modal "cannot change part of an array" dialog after earlier edits succeeded.
                var edits = new List<(ExcelWorksheet Sheet, string Address, string Text, object? Content, bool Literal, FormulaMode Mode)>();
                foreach (var ws in worksheets)
                {
                    foreach (var address in FindAddresses(ws, find, inFormulas, matchCase, matchEntireCell))
                    {
                        var cell = ws.Range[address];
                        try
                        {
                            var mode = ReplacementMode(cell, address, inFormulas);
                            if (mode == FormulaMode.Skip) continue;
                            var isFormula = cell.HasFormula is true;
                            var value = ConvertScalar(cell.Value2);
                            var formula = inFormulas && isFormula ? mode switch
                            {
                                FormulaMode.LegacyArray => cell.FormulaArray as string,
                                FormulaMode.Dynamic => cell.Formula2 as string,
                                _ => cell.Formula as string
                            } : null;
                            var text = SearchText(value, formula, inFormulas);
                            if (text is null) continue;
                            var newText = matchEntireCell ? replacement : text.Replace(find, replacement, comparison);
                            var literal = !matchEntireCell && !isFormula && (value is string || newText.StartsWith('='));
                            if (mode == FormulaMode.LegacyArray && newText.StartsWith('=') && newText.Length > 255)
                            {
                                throw OfficeMcpException.InvalidData(
                                    $"ячейка {address}: формула массива превышает предел FormulaArray в 255 символов");
                            }
                            if (edits.Count == MaxPreparedLiveEdits)
                                throw OfficeMcpException.InvalidData($"Более {MaxPreparedLiveEdits} замен. Разделите операцию по листам.");
                            edits.Add((ws, address, newText, literal ? newText : ToCellContent(newText), literal, mode));
                        }
                        finally
                        {
                            ComRelease.Release(cell);
                        }
                    }
                }

                var cells = new List<string>();
                foreach (var edit in edits)
                {
                    var cell = edit.Sheet.Range[edit.Address];
                    try
                    {
                        if (edit.Literal)
                        {
                            cell.Formula = "'" + edit.Text;
                        }
                        else if (edit.Text.StartsWith('='))
                        {
                            if (edit.Mode == FormulaMode.LegacyArray) cell.FormulaArray = edit.Text;
                            else if (edit.Mode == FormulaMode.Dynamic) cell.Formula2 = edit.Text;
                            else cell.Formula = edit.Text;
                        }
                        else
                        {
                            // Prevent Excel from auto-converting text such as "1,234" under the current locale.
                            if (edit.Content is string text) cell.Formula = "'" + text;
                            else cell.Value2 = edit.Content;
                        }

                        if (cells.Count < MaxFindResults) cells.Add($"{edit.Sheet.Name}!{edit.Address}");
                    }
                    finally
                    {
                        ComRelease.Release(cell);
                    }
                }

                return new ReplaceResult(edits.Count, cells.ToArray(), edits.Count > MaxFindResults);
            }
            finally
            {
                ComRelease.Release(worksheets.ToArray());
                ComRelease.Release(wb);
            }
        }, cancellationToken);
    }

    public Task<string> CopyRangeAsync(string workbook, string sheet, string source, string destination, string? destSheet = null, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var sourceBounds = RangeRef.Parse(source);
            var destStart = RangeRef.Parse(destination).Start;
            var destBounds = RangeRef.FromDimensions(destStart, sourceBounds.RowCount, sourceBounds.ColumnCount);

            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            ExcelWorksheet? destWs = null;
            ExcelRange? src = null;
            ExcelRange? dest = null;
            var separateDest = destSheet is not null;
            try
            {
                ws = GetWorksheet(wb, sheet);
                destWs = separateDest ? GetWorksheet(wb, destSheet!) : ws;
                src = ws.Range[sourceBounds.Address];
                dest = destWs.Range[destStart.Address];
                src.Copy(dest);
                return destBounds.Address;
            }
            finally
            {
                ComRelease.Release(dest, src);
                // Count acquisitions by branch: an explicit destSheet is a separate RCW even on the same sheet.
                if (separateDest)
                {
                    ComRelease.Release(destWs);
                }

                ComRelease.Release(ws, wb);
            }
        }, cancellationToken);

    public Task<string> PasteSpecialAsync(string workbook, string sheet, string source, string destination, string paste = "all", bool transpose = false, string? destSheet = null, CancellationToken cancellationToken = default)
    {
        var pasteType = ParsePasteType(paste);
        return com.InvokeAsync(() =>
        {
            var sourceBounds = RangeRef.Parse(source);
            var destStart = RangeRef.Parse(destination).Start;
            var rows = transpose ? sourceBounds.ColumnCount : sourceBounds.RowCount;
            var columns = transpose ? sourceBounds.RowCount : sourceBounds.ColumnCount;
            var destBounds = RangeRef.FromDimensions(destStart, rows, columns);

            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            ExcelWorksheet? destWs = null;
            ExcelRange? src = null;
            ExcelRange? dest = null;
            var separateDest = destSheet is not null && !string.Equals(sheet, destSheet, StringComparison.OrdinalIgnoreCase);
            var copied = false;
            RunPaste(() =>
            {
                ws = GetWorksheet(wb, sheet);
                destWs = separateDest ? GetWorksheet(wb, destSheet!) : ws;
                src = ws.Range[sourceBounds.Address];
                dest = destWs.Range[destStart.Address];
                src.Copy();
                copied = true;
                dest.PasteSpecial(pasteType, ExcelInterop.XlPasteSpecialOperation.xlPasteSpecialOperationNone, false, transpose);
            }, () =>
            {
                // Clear the marching-ants clipboard even if PasteSpecial failed after Copy.
                if (copied)
                {
                    var app = apps.TryGetRunningApplication();
                    if (app is not null)
                    {
                        app.CutCopyMode = (ExcelInterop.XlCutCopyMode)0; // app RCW is manager-owned
                    }
                }

            }, () => ComRelease.Release(dest, src, separateDest ? destWs : null, ws, wb), apps.WarnCleanup);
            return destBounds.Address;
        }, cancellationToken);
    }

    internal static void RunPaste(Action paste, Action reset, Action release, Action<Exception> warn)
    {
        OfficeClose.CloseAndCleanup(paste, () =>
        {
            try { reset(); }
            finally { release(); }
        }, warn);
    }

    public Task<string> ClearRangeAsync(string workbook, string sheet, string range, string mode = "contents", CancellationToken cancellationToken = default)
    {
        var bounds = RangeRef.Parse(range);
        var clearMode = ParseClearMode(mode);
        return com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            ExcelRange? rng = null;
            try
            {
                ws = GetWorksheet(wb, sheet);
                rng = ws.Range[bounds.Address];
                switch (clearMode)
                {
                    case "all":
                        rng.Clear();
                        break;
                    case "formats":
                        rng.ClearFormats();
                        break;
                    default:
                        rng.ClearContents();
                        break;
                }

                return bounds.Address;
            }
            finally
            {
                ComRelease.Release(rng, ws, wb);
            }
        }, cancellationToken);
    }

    public Task<string> SortAsync(string workbook, string sheet, string range, IReadOnlyList<SortKey> keys, bool hasHeader = false, CancellationToken cancellationToken = default)
    {
        if (keys is null || keys.Count == 0)
        {
            throw OfficeMcpException.InvalidData("нужен хотя бы один ключ сортировки");
        }

        var bounds = RangeRef.Parse(range);
        return com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            ExcelRange? rng = null;
            ExcelInterop.Sort? sort = null;
            ExcelInterop.SortFields? fields = null;
            try
            {
                ws = GetWorksheet(wb, sheet);
                rng = ws.Range[bounds.Address];
                sort = ws.Sort;
                fields = sort.SortFields;
                fields.Clear();
                foreach (var key in keys)
                {
                    var column = CellRef.ParseColumn(key.Column);
                    if (column < bounds.Start.Column || column > bounds.End.Column)
                    {
                        throw OfficeMcpException.InvalidData($"ключ сортировки '{key.Column}' вне диапазона {bounds.Address}");
                    }

                    var band = $"{key.Column}{bounds.Start.Row}:{key.Column}{bounds.End.Row}";
                    ExcelRange? keyRange = null;
                    ExcelInterop.SortField? field = null;
                    try
                    {
                        keyRange = ws.Range[band];
                        field = fields.Add(keyRange, ExcelInterop.XlSortOn.xlSortOnValues,
                            key.Ascending ? ExcelInterop.XlSortOrder.xlAscending : ExcelInterop.XlSortOrder.xlDescending);
                    }
                    finally
                    {
                        ComRelease.Release(field, keyRange);
                    }
                }

                sort.SetRange(rng);
                sort.Header = hasHeader ? ExcelInterop.XlYesNoGuess.xlYes : ExcelInterop.XlYesNoGuess.xlNo;
                sort.MatchCase = false;
                sort.Apply();
                return bounds.Address;
            }
            finally
            {
                ComRelease.Release(fields, sort, rng, ws, wb);
            }
        }, cancellationToken);
    }

    public Task<FilterResult> FilterAsync(string workbook, string sheet, string range, string? column = null, string? criteria1 = null, string? criteria2 = null, string op = "and", bool clear = false, CancellationToken cancellationToken = default)
    {
        var bounds = RangeRef.Parse(range);
        var operatorValue = op?.ToLowerInvariant() switch
        {
            "or" => ExcelInterop.XlAutoFilterOperator.xlOr,
            "and" => ExcelInterop.XlAutoFilterOperator.xlAnd,
            _ => throw OfficeMcpException.InvalidData("оператор фильтра должен быть 'and' или 'or'"),
        };
        if (criteria1 is not null || criteria2 is not null)
        {
            if (string.IsNullOrWhiteSpace(column) || criteria1 is null || clear)
                throw OfficeMcpException.InvalidData("укажите column и criteria1 без clear для применения фильтра");
        }
        var field = column is null ? 0 : CellRef.ParseColumn(column) - bounds.Start.Column + 1;
        if (column is not null && (field < 1 || field > bounds.ColumnCount))
            throw OfficeMcpException.InvalidData($"столбец фильтра '{column}' вне диапазона {bounds.Address}");
        return com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            ExcelRange? rng = null;
            ExcelInterop.ListObject? table = null;
            try
            {
                ws = GetWorksheet(wb, sheet);
                table = FindTable(ws, bounds, mutating: clear || criteria1 is not null);
                if (clear)
                {
                    if (table is not null)
                    {
                        // A table owns its AutoFilter (Worksheet.AutoFilterMode stays false);
                        // removing it shows all rows and drops the criteria from the table.
                        table.ShowAutoFilter = false;
                    }
                    else if (ws.AutoFilterMode)
                    {
                        ws.AutoFilterMode = false;
                    }

                    return new FilterResult(sheet, false, false, null);
                }

                if (criteria1 is not null)
                {
                    rng = table is null ? ws.Range[bounds.Address] : table.Range;
                    // Excel numbers filter fields from the left edge of the table.
                    if (table is not null) field += bounds.Start.Column - rng.Column;
                    rng.AutoFilter(field, criteria1, operatorValue, criteria2 ?? Type.Missing);
                }

                // No criteria and no clear: report the current status without mutating it.
                return DescribeFilter(ws, sheet, table);
            }
            finally
            {
                ComRelease.Release(table, rng, ws, wb);
            }
        }, cancellationToken);
    }

    public Task<RemoveDuplicatesResult> RemoveDuplicatesAsync(string workbook, string sheet, string range, IReadOnlyList<string> columns, bool hasHeader = false, CancellationToken cancellationToken = default)
    {
        if (columns is null || columns.Count == 0)
        {
            throw OfficeMcpException.InvalidData("нужен хотя бы один столбец для поиска дубликатов");
        }

        var bounds = RangeRef.Parse(range);
        return com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            ExcelWorksheet? ws = null;
            ExcelRange? rng = null;
            try
            {
                ws = GetWorksheet(wb, sheet);
                rng = ws.Range[bounds.Address];
                var fields = new object[columns.Count];
                for (var i = 0; i < columns.Count; i++)
                {
                    var field = CellRef.ParseColumn(columns[i]) - bounds.Start.Column + 1;
                    if (field < 1 || field > bounds.ColumnCount)
                    {
                        throw OfficeMcpException.InvalidData($"столбец '{columns[i]}' вне диапазона {bounds.Address}");
                    }

                    fields[i] = field;
                }

                var firstColumn = $"{CellRef.ColumnName(bounds.Start.Column)}{bounds.Start.Row}:{CellRef.ColumnName(bounds.Start.Column)}{bounds.End.Row}";
                var before = CountNonEmpty(ws, firstColumn, hasHeader);
                rng.RemoveDuplicates(fields, hasHeader ? ExcelInterop.XlYesNoGuess.xlYes : ExcelInterop.XlYesNoGuess.xlNo);
                var after = CountNonEmpty(ws, firstColumn, hasHeader);
                return new RemoveDuplicatesResult(before - after, after);
            }
            finally
            {
                ComRelease.Release(rng, ws, wb);
            }
        }, cancellationToken);
    }

    /// <summary>Collects matching cell addresses via Find/FindNext, stopping when the search wraps around.</summary>
    private static IEnumerable<string> FindAddresses(ExcelWorksheet ws, string query, bool inFormulas, bool matchCase, bool whole, int? limit = null)
    {
        // Literal search: Excel Find treats * and ? as wildcards and ~ as
        // the escape character, so escape all three (tilde first).
        var literalQuery = query.Replace("~", "~~").Replace("*", "~*").Replace("?", "~?");
        ExcelRange? used = null;
        ExcelRange? last = null;
        ExcelRange? found = null;
        try
        {
            used = ws.UsedRange;
            // Find starts AFTER the After cell: anchoring it to the last cell makes the
            // search begin at the top-left, so addresses come in row-major order.
            last = ws.Range[RangeBounds(used).End.Address];
            ExcelRange? FindFrom(object after) => used.Find(literalQuery,
                After: after,
                LookIn: inFormulas ? ExcelInterop.XlFindLookIn.xlFormulas : ExcelInterop.XlFindLookIn.xlValues,
                LookAt: whole ? ExcelInterop.XlLookAt.xlWhole : ExcelInterop.XlLookAt.xlPart,
                SearchOrder: ExcelInterop.XlSearchOrder.xlByRows,
                SearchDirection: ExcelInterop.XlSearchDirection.xlNext,
                MatchCase: matchCase);
            // If the last row is filtered out, Excel can report no match for this
            // explicit After even when a visible cell matches. Retry from Excel's default.
            found = FindFrom(last) ?? FindFrom(Type.Missing);
            if (found is null) yield break;
            var first = (string)found.Address[false, false];
            long count = 0;
            while (found is not null)
            {
                yield return (string)found.Address[false, false];
                if (++count == limit) yield break;
                var next = used.FindNext(found);
                ComRelease.Release(found);
                found = next;
                if (found is null || (string)found.Address[false, false] == first) yield break;
                if (count >= 1_000_000)
                    throw OfficeMcpException.InvalidData("Не удалось завершить поиск. Уточните условие.");
            }
        }
        finally
        {
            ComRelease.Release(found, last, used);
        }
    }

    private static FilterResult DescribeFilter(ExcelWorksheet ws, string sheet, ExcelInterop.ListObject? table)
    {
        ExcelInterop.AutoFilter? autoFilter = null;
        ExcelRange? filterRange = null;
        ExcelInterop.Filters? filters = null;
        try
        {
            if (table is not null)
            {
                if (!table.ShowAutoFilter)
                {
                    return new FilterResult(sheet, false, false, null);
                }

                autoFilter = table.AutoFilter;
            }
            else
            {
                if (!ws.AutoFilterMode)
                {
                    return new FilterResult(sheet, false, false, null);
                }

                autoFilter = ws.AutoFilter;
            }

            filterRange = autoFilter.Range;
            var address = (string)filterRange.Address[false, false];
            filters = autoFilter.Filters;
            var filtered = false;
            for (var i = 1; i <= filters.Count; i++)
            {
                ExcelInterop.Filter? filter = null;
                try
                {
                    filter = filters[i];
                    if (filter.On)
                    {
                        filtered = true;
                    }
                }
                finally
                {
                    ComRelease.Release(filter);
                }
            }

            return new FilterResult(sheet, true, filtered, address);
        }
        finally
        {
            ComRelease.Release(filters, filterRange, autoFilter);
        }
    }

    /// <summary>The table whose range overlaps the requested bounds (largest overlap wins);
    /// null when the range is not part of a table. Neighbouring tables are never matched.</summary>
    private static ExcelInterop.ListObject? FindTable(ExcelWorksheet ws, RangeRef bounds, bool mutating)
    {
        ExcelInterop.ListObjects? tables = null;
        ExcelInterop.ListObject? best = null;
        try
        {
            tables = ws.ListObjects;
            long bestOverlap = 0;
            for (var i = 1; i <= tables.Count; i++)
            {
                var table = tables[i];
                ExcelRange? range = null;
                try
                {
                    range = table.Range;
                    var tb = RangeRef.Parse((string)range.Address[false, false]);
                    var rows = Math.Min(tb.End.Row, bounds.End.Row) - Math.Max(tb.Start.Row, bounds.Start.Row) + 1;
                    var cols = Math.Min(tb.End.Column, bounds.End.Column) - Math.Max(tb.Start.Column, bounds.Start.Column) + 1;
                    var overlap = rows > 0 && cols > 0 ? (long)rows * cols : 0;
                    if (mutating && overlap > 0 && overlap != (long)bounds.RowCount * bounds.ColumnCount)
                        throw OfficeMcpException.InvalidData($"диапазон фильтра {bounds.Address} выходит за границы таблицы {tb.Address}");
                    if (overlap > bestOverlap)
                    {
                        ComRelease.Release(best);
                        best = table;
                        bestOverlap = overlap;
                        table = null;
                    }
                }
                finally
                {
                    ComRelease.Release(range, table);
                }
            }

            return best;
        }
        catch
        {
            ComRelease.Release(best);
            throw;
        }
        finally
        {
            ComRelease.Release(tables);
        }
    }

    private static int CountNonEmpty(ExcelWorksheet ws, string columnBand, bool hasHeader)
    {
        ExcelRange? rng = null;
        try
        {
            rng = ws.Range[columnBand];
            var raw = rng.Value2;
            var count = 0;
            if (raw is object[,] array)
            {
                for (var r = 1; r <= array.GetLength(0); r++)
                {
                    if (hasHeader && r == 1)
                    {
                        continue;
                    }

                    if (array[r, 1] is not null)
                    {
                        count++;
                    }
                }
            }
            else if (!hasHeader && raw is not null)
            {
                count = 1;
            }

            return count;
        }
        finally
        {
            ComRelease.Release(rng);
        }
    }

    private static ExcelInterop.XlPasteType ParsePasteType(string paste) => paste?.ToLowerInvariant() switch
    {
        "all" or null or "" => ExcelInterop.XlPasteType.xlPasteAll,
        "values" => ExcelInterop.XlPasteType.xlPasteValues,
        "formulas" => ExcelInterop.XlPasteType.xlPasteFormulas,
        "formats" => ExcelInterop.XlPasteType.xlPasteFormats,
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
