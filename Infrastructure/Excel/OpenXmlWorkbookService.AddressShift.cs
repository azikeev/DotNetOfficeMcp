using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Excel;

public sealed partial class OpenXmlWorkbookService
{
    private enum SqrefKind { Cells, FullColumns, FullRows }

    private static bool TryParseSqrefToken(string text, out RangeRef bounds, out SqrefKind kind)
    {
        bounds = default;
        kind = SqrefKind.Cells;
        RefRange? parsed;
        try { parsed = ParseRangeToken(text, "_"); }
        catch (OfficeMcpException) { return false; }
        if (parsed is not { IsValid: true }) return false;
        bounds = new(new(parsed.NR1, parsed.NC1), new(parsed.NR2, parsed.NC2));
        if (WholeColumnPattern.IsMatch(text)) kind = SqrefKind.FullColumns;
        if (WholeRowPattern.IsMatch(text)) kind = SqrefKind.FullRows;
        return true;
    }

    private readonly record struct Sqref(string Text, RangeRef Bounds, SqrefKind Kind)
    {
        public bool MovesAlong(bool rows) => Kind != (rows ? SqrefKind.FullColumns : SqrefKind.FullRows);

        public string Shift(bool rows, int delta)
        {
            if (delta == 0 || !MovesAlong(rows)) return Text;
            var kind = Kind;
            var parsed = ParseRangeToken(Text, "_")!;
            string Endpoint(int row, int col, bool absRow, bool absCol)
            {
                if (rows) row += delta;
                else col += delta;
                var column = kind == SqrefKind.FullRows ? "" : (absCol ? "$" : "") + CellRef.ColumnName(col);
                return kind == SqrefKind.FullColumns ? column : column + (absRow ? "$" : "") + row;
            }
            var first = Endpoint(parsed.R1, parsed.C1, parsed.AbsR1, parsed.AbsC1);
            return Text.Contains(':') ? first + ":" + Endpoint(parsed.R2, parsed.C2, parsed.AbsR2, parsed.AbsC2) : first;
        }
    }

    private static Sqref[] ParseSqref(string? text)
    {
        if (string.IsNullOrWhiteSpace(text)) throw OfficeMcpException.InvalidData("пустой sqref; используйте Live");
        return text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Select(token =>
            TryParseSqrefToken(token, out var bounds, out var kind) ? new Sqref(token, bounds, kind)
                : throw OfficeMcpException.InvalidData($"непонятный адрес sqref '{token}'; используйте Live")).ToArray();
    }
}
