using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using Xm = DocumentFormat.OpenXml.Office.Excel;
using DC = DocumentFormat.OpenXml.Drawing.Charts;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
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

    private readonly record struct BandChange(string Sheet, bool Rows, bool Insert, int Start, int Count)
    {
        public int End => Start + Count - 1;
    }

    private static string? ShiftAddress(Sqref region, BandChange change, string label, bool allowDelete = true)
    {
        if (!region.MovesAlong(change.Rows)) return region.Text;
        var first = AxisStart(region.Bounds, change.Rows);
        var last = AxisEnd(region.Bounds, change.Rows);
        CheckRectIntersection(first, last, change.Rows, change.Insert, change.Start, change.End, label);
        if (last < change.Start) return region.Text;
        if (!change.Insert && last <= change.End)
        {
            if (allowDelete) return null;
            throw OfficeMcpException.InvalidData($"удаление затрагивает {label}; используйте Live");
        }
        if (change.Insert && last > (change.Rows ? CellRef.MaxRow : CellRef.MaxColumn) - change.Count)
            throw OfficeMcpException.InvalidData($"переполнение адреса {label}; используйте Live");
        return region.Shift(change.Rows, change.Insert ? change.Count : -change.Count);
    }

    private static string? LinkTarget(string text, string owner, string sheet, string? rename, BandChange? change)
    {
        var prefix = text.StartsWith('#') ? "#" : "";
        var pos = prefix.Length;
        var qualified = TryReadSheetName(text, ref pos, out var name) && pos < text.Length && text[pos] == '!';
        if (!(qualified ? name : owner).Equals(sheet, StringComparison.OrdinalIgnoreCase)) return text;
        var token = text[(qualified ? pos + 1 : prefix.Length)..];
        if (change is null)
            return !qualified ? text : rename is null ? null : prefix + QuoteSheetName(rename) + "!" + token;
        if (!TryParseSqrefToken(token, out var bounds, out var kind))
        {
            if (token.Contains(':') || token.Contains('!'))
                throw OfficeMcpException.InvalidData($"непонятная цель гиперссылки '{text}'; используйте Live");
            return text; // A defined name follows the name's own definition.
        }
        var result = ShiftAddress(new(token, bounds, kind), change.Value, $"цель гиперссылки '{text}'");
        return result is null ? null : text[..^token.Length] + result;
    }

    private static void PlanLinks(WorkbookPart book, List<Action> edits, string sheet,
        BandChange? change = null, string? rename = null)
    {
        foreach (var (tab, part) in GridSheets(book))
        {
            var owner = tab.Name!.Value!;
            if (part.Worksheet!.GetFirstChild<Hyperlinks>() is not { } links) continue;
            foreach (var link in links.Elements<Hyperlink>())
            {
                var place = link.Reference?.Value;
                var target = link.Location?.Value;
                var remove = false;
                if (change is { } band && owner.Equals(sheet, StringComparison.OrdinalIgnoreCase))
                {
                    if (place is null || !TryParseSqrefToken(place, out var bounds, out var kind) || kind != SqrefKind.Cells)
                        throw OfficeMcpException.InvalidData($"адрес гиперссылки '{place}'; используйте Live");
                    place = ShiftAddress(new(place, bounds, kind), band, $"гиперссылку '{place}'", bounds.Start == bounds.End);
                    remove = place is null;
                }
                if (!remove && link.Id is null && target is not null)
                {
                    target = LinkTarget(target, owner, sheet, rename, change);
                    remove = target is null;
                }
                if (!remove && place == link.Reference?.Value && target == link.Location?.Value) continue;
                EnsureSheetEditable(part);
                edits.Add(() =>
                {
                    if (remove)
                    {
                        link.Remove();
                        if (!links.HasChildren) links.Remove();
                        if (link.Id?.Value is { } id && !part.Worksheet.Descendants().Any(e =>
                            e.GetAttributes().Any(a => a.NamespaceUri == RelationshipsNamespace && a.Value == id)))
                            part.DeleteReferenceRelationship(id);
                    }
                    else
                    {
                        link.Reference = place;
                        if (target is not null) link.Location = target;
                    }
                });
            }
        }
    }

    private static void RewriteLinks(WorkbookPart book, string sheet, string? rename = null)
    {
        var edits = new List<Action>();
        PlanLinks(book, edits, sheet, rename: rename);
        foreach (var edit in edits) edit();
    }

    private static Sqref[] ParseSqref(string? text)
    {
        if (string.IsNullOrWhiteSpace(text)) throw OfficeMcpException.InvalidData("пустой sqref; используйте Live");
        return text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Select(token =>
            TryParseSqrefToken(token, out var bounds, out var kind) ? new Sqref(token, bounds, kind)
                : throw OfficeMcpException.InvalidData($"непонятный адрес sqref '{token}'; используйте Live")).ToArray();
    }

    private static IEnumerable<ChartPart> EnumerateChartParts(WorkbookPart book) =>
        book.WorksheetParts.Select(p => p.DrawingsPart).Concat(book.ChartsheetParts.Select(p => p.DrawingsPart))
            .OfType<DrawingsPart>().SelectMany(p => p.ChartParts).DistinctBy(p => p.Uri);

    private static void RewriteChartSources(WorkbookPart book, string oldName, string newName, bool deleted)
    {
        foreach (var part in EnumerateChartParts(book))
            if (part.ChartSpace is { } chart && RewriteFormulas(chart.Descendants<DC.Formula>(), oldName, newName, deleted))
            {
                foreach (var owner in part.GetParentParts().OfType<DrawingsPart>().SelectMany(d => d.GetParentParts()).OfType<WorksheetPart>())
                    EnsureSheetEditable(owner);
                chart.Save();
            }
    }

    private static ScanContext BandContext(WorkbookPart book)
    {
        var order = book.Workbook!.Descendants<Sheet>().Select(s => s.Name!.Value!).ToArray();
        var context = new ScanContext
        {
            CurrentSheets = new(order, StringComparer.OrdinalIgnoreCase),
            SheetOrderBeforeDelete = order, DeletedTableNames = [], DeletedSheetName = "",
            Tables = new(StringComparer.OrdinalIgnoreCase), Names = []
        };
        foreach (var name in book.Workbook.Descendants<DefinedName>())
        {
            var scope = name.LocalSheetId is { } id && id.Value < order.Length ? order[id.Value] : null;
            context.Names[NameKey.Create(scope, name.Name!.Value!)] = name;
        }
        foreach (var (sheet, part) in GridSheets(book))
            foreach (var table in TablesOnSheet(part))
            {
                var span = new TableSpan(sheet.Name!.Value!, RangeRef.Parse(table.Reference!.Value!));
                if (table.Name?.Value is { } name) context.Tables[name] = span;
                if (table.DisplayName?.Value is { } display) context.Tables[display] = span;
            }
        return context;
    }

    private static void CheckVisualSources(WorkbookPart book, string sheet, bool band, ScanContext context)
    {
        void Check(string source, string? owner)
        {
            var visiting = new HashSet<NameKey>();
            var done = new HashSet<NameKey>();
            bool Depends(string text, string? scope)
            {
                if (string.IsNullOrWhiteSpace(text)) return true;
                var refs = ScanFormulaRefs(text, context, scope);
                if (refs.Uncertain || refs.Ranges.Any(r => r.Sheet.Equals(sheet, StringComparison.OrdinalIgnoreCase))) return true;
                foreach (var key in refs.Names)
                {
                    if (done.Contains(key)) continue;
                    if (!visiting.Add(key) || visiting.Count > 256 || Depends(context.Names[key].Text, key.Scope)) return true;
                    visiting.Remove(key);
                    done.Add(key);
                }
                return false;
            }
            if (Depends(source, owner))
                throw OfficeMcpException.InvalidData($"источник диаграммы или спарклайна '{source}' может зависеть от листа '{sheet}'; используйте Live");
        }

        if (band)
            foreach (var chart in EnumerateChartParts(book))
                foreach (var formula in chart.ChartSpace!.Descendants<DC.Formula>()) Check(formula.Text, null);

        foreach (var (tab, part) in GridSheets(book))
            foreach (var group in part.Worksheet!.Descendants<X14.SparklineGroup>())
            {
                var owner = tab.Name!.Value!;
                foreach (var source in group.Descendants<Xm.Formula>()) Check(source.Text, owner);
                if (band)
                    foreach (var location in group.Descendants<Xm.ReferenceSequence>()) Check(location.Text, owner);
            }
    }
}
