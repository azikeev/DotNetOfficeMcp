using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Excel;

/// <summary>R18-07: size guards evaluated before a dense operation materializes rows/cells,
/// so an enormous request fails fast instead of overflowing int arithmetic or allocating gigabytes.</summary>
internal static class ExcelRangeLimits
{
    /// <summary>One full column (1 048 576 cells) is the largest rectangle a dense file/live
    /// operation may materialize; two columns are rejected with a hint to split the request.</summary>
    public const int MaxDenseCells = 1_048_576;
    public const int MaxReadCells = 250_000;

    internal static void CheckReadable(int rows, int columns, bool live) =>
        CheckReadable(rows, columns, live, MaxReadCells);

    internal static void CheckReadable(int rows, int columns, bool live, int maxCells)
    {
        if (rows < 1 || columns < 1 || (long)rows * columns > maxCells)
            throw OfficeMcpException.InvalidData(
                $"для чтения {(live ? "Live" : "File")} требуется от 1 до {maxCells} ячеек на странице. Уменьшите диапазон.");
    }

    internal static (RangeRef Page, string? Next) ReadPage(RangeRef request, int limit, bool live)
    {
        var count = Math.Min(request.RowCount, limit / request.ColumnCount);
        CheckReadable(count, request.ColumnCount, live, limit);
        if (count == request.RowCount)
            return (request, null);

        var page = RangeRef.FromDimensions(request.Start, count, request.ColumnCount);
        var next = new RangeRef(new CellRef(page.End.Row + 1, request.Start.Column), request.End);
        return (page, next.Address);
    }

    /// <summary>Validates a 1-based band [start, start+count-1] within [1, max]. The end is computed
    /// in long so an oversized count cannot overflow int and wrap past the bound. Throws InvalidData.</summary>
    public static (int Start, int End) Band(int start, int count, int max)
    {
        if (start < 1 || count < 1)
        {
            throw OfficeMcpException.InvalidData(
                $"диапазон структурной операции выходит за пределы листа (start={start}, count={count})");
        }

        var end = (long)start + count - 1;
        if (end > max)
        {
            throw OfficeMcpException.InvalidData(
                $"диапазон структурной операции выходит за пределы листа (start={start}, count={count})");
        }

        return (start, (int)end);
    }

    /// <summary>Rejects a dense rectangle larger than MaxDenseCells before any cell is built.
    /// The area is computed in long so a huge rows×columns cannot overflow int.</summary>
    public static void CheckDense(int rows, int columns)
    {
        if (rows < 1 || columns < 1)
        {
            throw OfficeMcpException.InvalidData($"пустой диапазон ({rows}×{columns})");
        }

        var cells = (long)rows * columns;
        if (cells > MaxDenseCells)
        {
            throw OfficeMcpException.InvalidData(
                $"диапазон слишком велик для плотной операции ({cells} ячеек, лимит {MaxDenseCells}); разбейте запрос на части или используйте live-режим");
        }
    }
}
