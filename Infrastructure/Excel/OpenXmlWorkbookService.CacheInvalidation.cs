using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Excel;

/// <summary>CODE_REVIEW_14 R14-01: transitive cache invalidation after a sheet delete. A queue
/// over a reverse dependency index (addresses, names, per-sheet intervals) marks every formula
/// reachable from a changed cell or name as stale — each formula is parsed once and each vertex
/// visited once, so long chains and cycles terminate without recursion. Whole-column/row ranges
/// stay intervals (no cell enumeration); shared followers are checked with their own $-aware
/// offset references; INDIRECT/OFFSET and unresolvable tokens make a formula uncertain (stale).</summary>
public sealed partial class OpenXmlWorkbookService
{
    internal readonly record struct NameKey(string? Scope, string Name)
    {
        public static NameKey Create(string? scope, string name) =>
            new(scope?.ToUpperInvariant(), name.ToUpperInvariant());
    }

    internal sealed class StaleSeeds
    {
        public HashSet<(string Sheet, string Cell)> Cells { get; } = new();
        public HashSet<NameKey> Names { get; } = new();

        /// <summary>R18-01: a written/cleared/copied range seeds every formula inside it and every
        /// consumer whose reference (single address or interval) intersects it.</summary>
        public HashSet<(string Sheet, RangeRef Range)> Ranges { get; } = new();
    }

    internal sealed record CacheInvalidationStats(int FormulasParsed, int VerticesVisited);

    /// <summary>A sheet-qualified range with per-component $ flags so shared-formula followers
    /// can shift only the relative parts of the master's references.</summary>
    private sealed record RefRange(string Sheet, int R1, int C1, int R2, int C2, bool AbsR1, bool AbsC1, bool AbsR2, bool AbsC2)
    {
        public int NR1 => Math.Min(R1, R2);
        public int NC1 => Math.Min(C1, C2);
        public int NR2 => Math.Max(R1, R2);
        public int NC2 => Math.Max(C1, C2);

        public RefRange Shift(int dr, int dc) => new(Sheet,
            AbsR1 ? R1 : R1 + dr, AbsC1 ? C1 : C1 + dc,
            AbsR2 ? R2 : R2 + dr, AbsC2 ? C2 : C2 + dc,
            AbsR1, AbsC1, AbsR2, AbsC2);

        public bool IsValid => R1 >= 1 && C1 >= 1 && R2 >= 1 && C2 >= 1
            && R1 <= CellRef.MaxRow && R2 <= CellRef.MaxRow && C1 <= CellRef.MaxColumn && C2 <= CellRef.MaxColumn;

        public bool Contains(int row, int col) => row >= NR1 && row <= NR2 && col >= NC1 && col <= NC2;
    }

    private sealed record FormulaRefs(List<RefRange> Ranges, List<NameKey> Names, bool Uncertain, bool SeedsItself);

    private abstract record DepVertex;
    private sealed record CellVertex(string Sheet, string Address, CellRef Pos, Cell Cell) : DepVertex;
    private sealed record NameVertex(NameKey Key, DefinedName Name) : DepVertex;

    private sealed record TableSpan(string Sheet, RangeRef Range);

    private sealed class ScanContext
    {
        public required IReadOnlyList<string> SheetOrderBeforeDelete { get; init; }
        public required HashSet<string> CurrentSheets { get; init; }
        public required Dictionary<NameKey, DefinedName> Names { get; init; }
        public required Dictionary<string, TableSpan> Tables { get; init; }
        public required HashSet<string> DeletedTableNames { get; init; }
        public required string DeletedSheetName { get; init; }

        /// <summary>CODE_REVIEW_16 R16-02: sheet order AFTER a structural operation (add/copy/move);
        /// null for cell edits and sheet deletes, where only the before-order matters.</summary>
        public IReadOnlyList<string>? SheetOrderAfter { get; init; }
    }

    private static readonly Regex CellPartPattern = new(@"^(\$?)([A-Za-z]{1,3})(\$?)([1-9][0-9]{0,6})$", RegexOptions.Compiled);
    private static readonly Regex WholeColumnPattern = new(@"^(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})$", RegexOptions.Compiled);
    private static readonly Regex WholeRowPattern = new(@"^(\$?)([1-9][0-9]{0,6}):(\$?)([1-9][0-9]{0,6})$", RegexOptions.Compiled);

    /// <summary>CODE_REVIEW_16 R16-01/02: add/copy/move change the workbook structure (sheet count,
    /// positions, 3D membership) without editing cells. Re-run the dependency analysis with empty
    /// seeds: SHEET/SHEETS/INDIRECT/OFFSET formulas are uncertain by nature, and a 3D formula whose
    /// participant sequence changed seeds itself, clearing its cache and propagating to consumers.</summary>
    internal static CacheInvalidationStats InvalidateStructureChangeCaches(
        WorkbookPart workbookPart,
        IReadOnlyList<string> orderBefore,
        IReadOnlyList<string> orderAfter) =>
        InvalidateDependentCaches(workbookPart, new StaleSeeds(), orderBefore, "", [], sheetOrderAfter: orderAfter);

    internal static CacheInvalidationStats InvalidateDependentCaches(
        WorkbookPart workbookPart,
        StaleSeeds seeds,
        IReadOnlyList<string> sheetOrderBeforeDelete,
        string deletedSheetName,
        IReadOnlyCollection<string> deletedTableNames,
        IReadOnlyList<string>? sheetOrderAfter = null)
    {
        var currentSheets = workbookPart.Workbook!.Descendants<Sheet>().Select(s => s.Name!.Value!).ToList();
        var sheetByPart = new Dictionary<WorksheetPart, string>();
        foreach (var (s, part) in GridSheets(workbookPart))
        {
            sheetByPart[part] = s.Name!.Value!;
        }

        // R17-03: index every existing cell (with or without a formula) so array outputs that carry
        // no <f> are still reachable, and remember each legacy array range keyed by its master vertex.
        var cellsBySheet = new Dictionary<(string Sheet, string Address), Cell>();
        var arrayByMaster = new Dictionary<CellVertex, RangeRef>();

        var names = new Dictionary<NameKey, DefinedName>();
        foreach (var dn in workbookPart.Workbook.Descendants<DefinedName>())
        {
            var scope = dn.LocalSheetId is { } id && (int)id.Value < currentSheets.Count
                ? currentSheets[(int)id.Value]
                : null;
            names[NameKey.Create(scope, dn.Name!.Value!)] = dn;
        }

        var tables = new Dictionary<string, TableSpan>(StringComparer.OrdinalIgnoreCase);
        foreach (var (part, sheetName) in sheetByPart)
        {
            foreach (var tp in part.TableDefinitionParts)
            {
                if (tp.Table is not { } t || t.Reference?.Value is not { } reference)
                {
                    continue;
                }

                var span = new TableSpan(sheetName, RangeRef.Parse(reference));
                if (t.Name?.Value is { } n)
                {
                    tables[n] = span;
                }
                if (t.DisplayName?.Value is { } displayName)
                {
                    tables[displayName] = span;
                }
            }
        }

        var ctx = new ScanContext
        {
            SheetOrderBeforeDelete = sheetOrderBeforeDelete,
            CurrentSheets = new HashSet<string>(currentSheets, StringComparer.OrdinalIgnoreCase),
            Names = names,
            Tables = tables,
            DeletedTableNames = new HashSet<string>(deletedTableNames, StringComparer.OrdinalIgnoreCase),
            DeletedSheetName = deletedSheetName,
            SheetOrderAfter = sheetOrderAfter,
        };

        var cellVertices = new Dictionary<(string Sheet, string Addr), CellVertex>();
        var nameVertices = new Dictionary<NameKey, NameVertex>();
        var cellConsumers = new Dictionary<(string Sheet, string Addr), List<DepVertex>>();
        var rangeConsumers = new Dictionary<string, List<(RefRange Range, DepVertex Owner)>>(StringComparer.OrdinalIgnoreCase);
        var nameConsumers = new Dictionary<NameKey, List<DepVertex>>();
        var groups = new Dictionary<(string Sheet, uint Si), (CellVertex Master, List<CellVertex> Followers)>();
        var vertexRefs = new Dictionary<DepVertex, FormulaRefs>();
        var parsed = 0;

        void Register(DepVertex vertex, FormulaRefs refs)
        {
            vertexRefs[vertex] = refs;
            foreach (var r in refs.Ranges)
            {
                if (r.NR1 == r.NR2 && r.NC1 == r.NC2)
                {
                    var key = (r.Sheet.ToUpperInvariant(), new CellRef(r.NR1, r.NC1).Address);
                    if (!cellConsumers.TryGetValue(key, out var list))
                    {
                        cellConsumers[key] = list = [];
                    }
                    list.Add(vertex);
                }
                else
                {
                    if (!rangeConsumers.TryGetValue(r.Sheet, out var list))
                    {
                        rangeConsumers[r.Sheet] = list = [];
                    }
                    list.Add((r, vertex));
                }
            }
            foreach (var nk in refs.Names)
            {
                if (!nameConsumers.TryGetValue(nk, out var list))
                {
                    nameConsumers[nk] = list = [];
                }
                list.Add(vertex);
            }
        }

        // Data edits must tolerate a malformed formula elsewhere in the book (structural rewrite
        // rejects it atomically on its own); treat an unparseable formula as uncertain so its cache
        // is cleared conservatively instead of aborting the whole invalidation.
        FormulaRefs SafeScan(string text, string? scope)
        {
            try
            {
                return ScanFormulaRefs(text, ctx, scope);
            }
            catch (OfficeMcpException)
            {
                return new FormulaRefs([], [], Uncertain: true, SeedsItself: false);
            }
        }

        // Parse every formula and name definition exactly once; build the reverse index.
        foreach (var (part, sheetName) in sheetByPart)
        {
            foreach (var cell in part.Worksheet!.Descendants<Cell>())
            {
                if (string.IsNullOrEmpty(cell.CellReference?.Value))
                {
                    continue;
                }

                var addr = cell.CellReference.Value!.ToUpperInvariant();
                cellsBySheet[(sheetName.ToUpperInvariant(), addr)] = cell;
                if (cell.CellFormula is not { } f)
                {
                    continue;
                }

                var pos = CellRef.Parse(addr);
                var vertex = new CellVertex(sheetName.ToUpperInvariant(), addr, pos, cell);
                cellVertices[(sheetName.ToUpperInvariant(), addr)] = vertex;
                var whatIf = f.FormulaType?.Value == CellFormulaValues.DataTable;
                if ((whatIf || f.FormulaType?.Value == CellFormulaValues.Array) && f.Reference?.Value is { } arrayRef)
                {
                    arrayByMaster[vertex] = RangeRef.Parse(arrayRef);
                }

                if (f.SharedIndex is { } si)
                {
                    var key = (sheetName.ToUpperInvariant(), si.Value);
                    if (!groups.TryGetValue(key, out var group))
                    {
                        groups[key] = group = (null!, []);
                    }

                    if (string.IsNullOrEmpty(f.Text))
                    {
                        group.Followers.Add(vertex);
                    }
                    else
                    {
                        groups[key] = (vertex, group.Followers);
                    }
                }

                if (whatIf)
                {
                    // What-If tables recalculate the workbook with substituted inputs. Their
                    // dependencies are not described by the (empty) formula text.
                    Register(vertex, new FormulaRefs([], [], Uncertain: true, SeedsItself: false));
                }
                else if (!string.IsNullOrEmpty(f.Text))
                {
                    parsed++;
                    Register(vertex, SafeScan(f.Text, sheetName));
                }
            }
        }

        foreach (var (key, dn) in names)
        {
            var vertex = new NameVertex(key, dn);
            nameVertices[key] = vertex;
            if (!string.IsNullOrEmpty(dn.Text))
            {
                parsed++;
                Register(vertex, SafeScan(dn.Text, key.Scope));
            }
        }

        // Shared followers depend on the master's references shifted by their own offset,
        // respecting $ flags; names and uncertainty carry over unchanged.
        foreach (var (_, group) in groups)
        {
            if (group.Master is not { } master || !vertexRefs.TryGetValue(master, out var masterRefs))
            {
                continue;
            }

            foreach (var follower in group.Followers)
            {
                var dr = follower.Pos.Row - master.Pos.Row;
                var dc = follower.Pos.Column - master.Pos.Column;
                var shifted = masterRefs.Ranges.Select(r => r.Shift(dr, dc)).Where(r => r.IsValid).ToList();
                Register(follower, new FormulaRefs(shifted, masterRefs.Names, masterRefs.Uncertain, masterRefs.SeedsItself));
            }
        }

        var visited = new HashSet<DepVertex>();
        var queue = new Queue<DepVertex>();
        void MarkStale(DepVertex v)
        {
            if (visited.Add(v))
            {
                queue.Enqueue(v);
            }
        }

        void EnqueueCellConsumers(string sheet, string addr, CellRef pos)
        {
            if (cellConsumers.TryGetValue((sheet, addr), out var direct))
            {
                foreach (var v in direct)
                {
                    MarkStale(v);
                }
            }
            if (rangeConsumers.TryGetValue(sheet, out var ranges))
            {
                foreach (var (range, owner) in ranges)
                {
                    if (range.Contains(pos.Row, pos.Column))
                    {
                        MarkStale(owner);
                    }
                }
            }
        }

        foreach (var (sheet, cell) in seeds.Cells)
        {
            var key = (sheet.ToUpperInvariant(), cell.ToUpperInvariant());
            if (cellVertices.TryGetValue(key, out var v))
            {
                MarkStale(v);
            }
            else
            {
                EnqueueCellConsumers(key.Item1, key.Item2, CellRef.Parse(cell));
            }
        }
        foreach (var (sheet, range) in seeds.Ranges)
        {
            var su = sheet.ToUpperInvariant();
            foreach (var (key, v) in cellVertices)
            {
                if (key.Sheet == su && Inside(range, v.Pos))
                {
                    MarkStale(v);
                }
            }

            foreach (var (key, list) in cellConsumers)
            {
                if (key.Sheet == su && CellRef.TryParse(key.Addr, out var pos) && Inside(range, pos))
                {
                    foreach (var v in list)
                    {
                        MarkStale(v);
                    }
                }
            }

            if (rangeConsumers.TryGetValue(sheet, out var ranges))
            {
                foreach (var (r, owner) in ranges)
                {
                    if (r.NR1 <= range.End.Row && range.Start.Row <= r.NR2 &&
                        r.NC1 <= range.End.Column && range.Start.Column <= r.NC2)
                    {
                        MarkStale(owner);
                    }
                }
            }
        }
        foreach (var nk in seeds.Names)
        {
            if (nameVertices.TryGetValue(nk, out var v))
            {
                MarkStale(v);
            }

            // R17-01/R18-01: a name change also clears consumers of its current binding even when
            // the definition was deleted (the vertex is gone but the consumers remain).
            if (nameConsumers.TryGetValue(nk, out var consumers))
            {
                foreach (var c in consumers)
                {
                    MarkStale(c);
                }
            }

            // Deleting a local name falls back to the global one: clear formulas on that sheet whose
            // unqualified reference now resolves globally. An explicit qualification to another sheet's
            // local name (Other!Rate) keeps its own binding and must not be touched.
            if (nk.Scope is { } scope)
            {
                var su = scope.ToUpperInvariant();
                foreach (var (vertex, refs) in vertexRefs)
                {
                    if (vertex is CellVertex cv && cv.Sheet == su &&
                        refs.Names.Any(k => k.Scope is null && k.Name == nk.Name))
                    {
                        MarkStale(vertex);
                    }
                }
            }
        }
        foreach (var (v, refs) in vertexRefs)
        {
            if (refs.Uncertain || refs.SeedsItself)
            {
                MarkStale(v);
            }
        }

        var partByWorksheet = sheetByPart.ToDictionary(kv => kv.Key.Worksheet!, kv => kv.Key);
        var dirty = new HashSet<WorksheetPart>();

        // R17-03: when a legacy array master goes stale, every existing output cell of its ref
        // loses its cache (outputs may carry no <f>) and their consumers are invalidated, including
        // formulas that reference an interior address or a range overlapping the array. No cells
        // are created.
        void StaleArrayOutputs(CellVertex master)
        {
            if (!arrayByMaster.TryGetValue(master, out var array))
            {
                return;
            }

            // R20-11: walk existing cells and recorded consumers inside the array, never the whole
            // rectangle — a sparse million-row array costs its few real cells, not a million addresses.
            foreach (var (key, output) in cellsBySheet)
            {
                if (key.Sheet != master.Sheet || !CellRef.TryParse(key.Address, out var pos) || !Inside(array, pos))
                {
                    continue;
                }

                if (!(output.CellFormula?.Text == "#REF!" &&
                      output.DataType?.Value == CellValues.Error &&
                      output.CellValue?.Text == "#REF!"))
                {
                    if (output.CellValue is not null || output.DataType is not null)
                    {
                        output.CellValue = null;
                        output.DataType = null;
                        dirty.Add(partByWorksheet[output.Ancestors<Worksheet>().First()]);
                    }
                }

                EnqueueCellConsumers(master.Sheet, key.Address, pos);
                if (cellVertices.TryGetValue((master.Sheet, key.Address), out var outputVertex))
                {
                    MarkStale(outputVertex);
                }
            }

            // Consumers of interior addresses that carry no cell still lose their cache.
            foreach (var (key, consumers) in cellConsumers)
            {
                if (key.Sheet != master.Sheet || cellsBySheet.ContainsKey((master.Sheet, key.Addr)) ||
                    !CellRef.TryParse(key.Addr, out var pos) || !Inside(array, pos))
                {
                    continue;
                }

                foreach (var v in consumers)
                {
                    MarkStale(v);
                }
            }

            foreach (var (key, vertex) in cellVertices)
            {
                if (key.Sheet != master.Sheet || cellsBySheet.ContainsKey((master.Sheet, key.Addr)) || !Inside(array, vertex.Pos))
                {
                    continue;
                }

                MarkStale(vertex);
            }

            if (rangeConsumers.TryGetValue(master.Sheet, out var ranges))
            {
                foreach (var (refRange, consumer) in ranges)
                {
                    if (refRange.R1 <= array.End.Row && array.Start.Row <= refRange.R2 &&
                        refRange.C1 <= array.End.Column && array.Start.Column <= refRange.C2)
                    {
                        MarkStale(consumer);
                    }
                }
            }
        }

        while (queue.Count > 0)
        {
            var v = queue.Dequeue();
            switch (v)
            {
                case CellVertex cv:
                    // A plain reference collapsed to a trusted #REF! error keeps its cache (R12);
                    // every other stale formula loses its cache so a values paste is rejected.
                    if (!(cv.Cell.CellFormula?.Text == "#REF!" &&
                          cv.Cell.DataType?.Value == CellValues.Error &&
                          cv.Cell.CellValue?.Text == "#REF!"))
                    {
                        if (cv.Cell.CellValue is not null || cv.Cell.DataType is not null)
                        {
                            cv.Cell.CellValue = null;
                            cv.Cell.DataType = null;
                            dirty.Add(partByWorksheet[cv.Cell.Ancestors<Worksheet>().First()]);
                        }
                    }

                    EnqueueCellConsumers(cv.Sheet, cv.Address, cv.Pos);
                    StaleArrayOutputs(cv);
                    if (cv.Cell.CellFormula?.SharedIndex is { } si &&
                        groups.TryGetValue((cv.Sheet, si.Value), out var g) && g.Master == cv)
                    {
                        foreach (var follower in g.Followers)
                        {
                            MarkStale(follower);
                        }
                    }
                    break;
                case NameVertex nv:
                    if (nameConsumers.TryGetValue(nv.Key, out var consumers))
                    {
                        foreach (var c in consumers)
                        {
                            MarkStale(c);
                        }
                    }
                    break;
            }
        }

        foreach (var part in dirty)
        {
            EnsureSheetEditable(part);
            part.Worksheet!.Save();
        }

        return new CacheInvalidationStats(parsed, visited.Count);
    }

    /// <summary>Extracts the dependencies of one formula text: sheet-qualified ranges (including
    /// 3D expansion over the original sheet order and structured table references), resolved
    /// defined names, and an uncertainty flag for INDIRECT/OFFSET/unresolvable addressing.
    /// String literals, external-book references and error tokens carry no dependencies.</summary>
    private static FormulaRefs ScanFormulaRefs(string text, ScanContext ctx, string? scopeSheet)
    {
        var ranges = new List<RefRange>();
        var names = new List<NameKey>();
        var uncertain = false;
        var seedsItself = false;

        void AddRange(RefRange range)
        {
            if (string.Equals(range.Sheet, ctx.DeletedSheetName, StringComparison.OrdinalIgnoreCase))
            {
                seedsItself = true;
            }
            if (range.IsValid)
            {
                ranges.Add(range);
            }
            else
            {
                uncertain = true;
            }
        }

        void AddTable(string tableName)
        {
            if (ctx.Tables.TryGetValue(tableName, out var span))
            {
                AddRange(new RefRange(span.Sheet, span.Range.Start.Row, span.Range.Start.Column,
                    span.Range.End.Row, span.Range.End.Column, true, true, true, true));
            }
            else if (ctx.DeletedTableNames.Contains(tableName))
            {
                seedsItself = true;
            }
            else
            {
                uncertain = true;
            }
        }

        void AddName(string? scope, string name)
        {
            if (scope is not null)
            {
                var local = NameKey.Create(scope, name);
                if (ctx.Names.ContainsKey(local))
                {
                    names.Add(local);
                    return;
                }
            }
            var global = NameKey.Create(null, name);
            if (ctx.Names.ContainsKey(global))
            {
                names.Add(global);
                return;
            }
            uncertain = true;
        }

        var i = 0;
        while (i < text.Length)
        {
            var ch = text[i];
            if (ch == '"')
            {
                var j = i + 1;
                while (j < text.Length)
                {
                    if (text[j] == '"')
                    {
                        if (j + 1 < text.Length && text[j + 1] == '"')
                        {
                            j += 2;
                            continue;
                        }
                        break;
                    }
                    j++;
                }
                i = j + 1;
                continue;
            }

            if (ch == '#')
            {
                var j = i + 1;
                while (j < text.Length && (char.IsLetterOrDigit(text[j]) || text[j] is '!' or '?'))
                {
                    j++;
                }
                i = j;
                continue;
            }

            if (ch == '[')
            {
                // External-book prefix at expression position: skip the bracket region and the
                // sheet/cell token it protects — none of it is a local dependency.
                var j = SkipBracketRegion(text, i);
                if (j < text.Length && (text[j] == '\'' || char.IsLetterOrDigit(text[j]) || text[j] is '_' or '.' or '$'))
                {
                    var pos = j;
                    if (TryReadSheetName(text, ref pos, out _))
                    {
                        j = pos;
                        if (j < text.Length && text[j] == '!')
                        {
                            j = SkipCellReference(text, j + 1);
                        }
                    }
                }
                i = j;
                continue;
            }

            if (ch == '\'' || char.IsLetterOrDigit(ch) || ch is '_' or '.' or '$')
            {
                string token;
                int tokenEnd;
                if (ch == '\'')
                {
                    var pos = i;
                    if (!TryReadSheetName(text, ref pos, out var quoted))
                    {
                        i++;
                        continue;
                    }
                    token = quoted;
                    tokenEnd = pos;
                }
                else
                {
                    tokenEnd = SkipCellReference(text, i);
                    token = text[i..tokenEnd];
                }

                var peek = tokenEnd;
                while (peek < text.Length && char.IsWhiteSpace(text[peek]))
                {
                    peek++;
                }

                if (peek < text.Length && text[peek] == '[' && !token.Contains(':'))
                {
                    // Structured table reference: Sales[...], Sales[[...],[...]]. The whole table
                    // range is used conservatively (covers any column/#This Row combination).
                    var end = SkipBracketRegion(text, peek);
                    AddTable(token);
                    i = end;
                    continue;
                }

                if (peek < text.Length && text[peek] == '!')
                {
                    var after = SkipCellReference(text, peek + 1);
                    var rest = text[(peek + 1)..after];

                    if (token.Contains('['))
                    {
                        // Quoted external prefix '[1]Jan'!A1 — not a local dependency.
                        i = after;
                        continue;
                    }

                    string? first = token;
                    string? second = null;
                    if (token.Contains(':'))
                    {
                        var parts = token.Split(':', 2);
                        first = parts[0];
                        second = parts[1];
                    }

                    if (second is not null)
                    {
                        // 3D range: expand over the original sheet order, inclusive.
                        var idx1 = IndexOfSheet(ctx.SheetOrderBeforeDelete, first);
                        var idx2 = IndexOfSheet(ctx.SheetOrderBeforeDelete, second);
                        if (idx1 < 0 || idx2 < 0)
                        {
                            uncertain = true;
                        }
                        else
                        {
                            for (var k = Math.Min(idx1, idx2); k <= Math.Max(idx1, idx2); k++)
                            {
                                var sheet = ctx.SheetOrderBeforeDelete[k];
                                if (string.Equals(sheet, ctx.DeletedSheetName, StringComparison.OrdinalIgnoreCase))
                                {
                                    seedsItself = true;
                                }
                                if (ParseRangeToken(rest, sheet) is { } r3d)
                                {
                                    AddRange(r3d);
                                }
                                else if (!rest.All(char.IsDigit))
                                {
                                    AddName(sheet, rest);
                                }
                            }

                            if (ctx.SheetOrderAfter is { } orderAfter)
                            {
                                // CODE_REVIEW_16 R16-02: compare the participant SEQUENCES, not sets —
                                // a reorder inside the range can change a floating-point sum.
                                var j1 = IndexOfSheet(orderAfter, first);
                                var j2 = IndexOfSheet(orderAfter, second);
                                if (j1 < 0 || j2 < 0)
                                {
                                    uncertain = true;
                                }
                                else
                                {
                                    var beforeSpan = ctx.SheetOrderBeforeDelete
                                        .Skip(Math.Min(idx1, idx2)).Take(Math.Abs(idx1 - idx2) + 1);
                                    var afterSpan = orderAfter
                                        .Skip(Math.Min(j1, j2)).Take(Math.Abs(j1 - j2) + 1);
                                    if (!beforeSpan.SequenceEqual(afterSpan, StringComparer.OrdinalIgnoreCase))
                                    {
                                        seedsItself = true;
                                    }
                                }
                            }
                        }
                        i = after;
                        continue;
                    }

                    if (after < text.Length && text[after] == '[')
                    {
                        // Sheet-qualified structured reference: Data!Sales[Col].
                        var end = SkipBracketRegion(text, after);
                        AddTable(rest);
                        i = end;
                        continue;
                    }

                    if (!ctx.CurrentSheets.Contains(first!) &&
                        !string.Equals(first, ctx.DeletedSheetName, StringComparison.OrdinalIgnoreCase))
                    {
                        uncertain = true;
                    }
                    else if (ParseRangeToken(rest, first!) is { } rQual)
                    {
                        AddRange(rQual);
                    }
                    else if (!rest.All(char.IsDigit))
                    {
                        // Sheet-qualified defined name (local to that sheet).
                        var nk = NameKey.Create(first, rest);
                        if (ctx.Names.ContainsKey(nk))
                        {
                            names.Add(nk);
                        }
                        else
                        {
                            uncertain = true;
                        }
                    }
                    i = after;
                    continue;
                }

                if (peek < text.Length && text[peek] == '(')
                {
                    // SHEET/SHEETS read the workbook structure (sheet index/count); deleting a
                    // sheet changes their result even when the arguments reference survivors.
                    var fn = token.StartsWith("_xlfn.", StringComparison.OrdinalIgnoreCase) ? token[6..] : token;
                    if (string.Equals(fn, "INDIRECT", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(fn, "OFFSET", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(fn, "SHEET", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(fn, "SHEETS", StringComparison.OrdinalIgnoreCase))
                    {
                        uncertain = true;
                    }
                    i = tokenEnd;
                    continue;
                }

                // Local token: cell/range, whole-column/row, name or numeric literal.
                if (scopeSheet is not null && ParseRangeToken(token, scopeSheet) is { } rLocal)
                {
                    AddRange(rLocal);
                }
                else if (token.All(c => char.IsDigit(c) || c == '.'))
                {
                    // numeric literal
                }
                else if (token.Length > 0)
                {
                    if (scopeSheet is null && CellRef.TryParse(token, out _))
                    {
                        // A global name with an unqualified local range has no fixed sheet.
                        uncertain = true;
                    }
                    else
                    {
                        AddName(scopeSheet, token);
                    }
                }
                i = tokenEnd;
                continue;
            }

            i++;
        }

        return new FormulaRefs(ranges, names, uncertain, seedsItself);
    }

    private static int IndexOfSheet(IReadOnlyList<string> order, string name)
    {
        for (var k = 0; k < order.Count; k++)
        {
            if (string.Equals(order[k], name, StringComparison.OrdinalIgnoreCase))
            {
                return k;
            }
        }
        return -1;
    }

    /// <summary>Balanced bracket region with apostrophe escapes (mirrors RewriteSheetRefs).</summary>
    private static int SkipBracketRegion(string text, int start)
    {
        var depth = 0;
        var j = start;
        while (j < text.Length)
        {
            var c = text[j];
            if (c == '\'')
            {
                j += 2;
                continue;
            }
            if (c == '[')
            {
                depth++;
            }
            else if (c == ']' && --depth == 0)
            {
                return j + 1;
            }
            j++;
        }
        throw OfficeMcpException.InvalidData($"незакрытая скобочная ссылка в формуле: {text}");
    }

    /// <summary>Parses A1, $A$1, A1:B2, A:A, $A:$C, 1:1 into a range with $ flags; null when the
    /// token is not a range. Whole-column/row ranges span the sheet borders without enumeration.</summary>
    private static RefRange? ParseRangeToken(string token, string sheet)
    {
        if (string.IsNullOrEmpty(sheet) || token.Length == 0)
        {
            return null;
        }

        if (WholeColumnPattern.Match(token) is { Success: true } mc)
        {
            var c1 = CellRef.ParseColumn(mc.Groups[2].Value);
            var c2 = CellRef.ParseColumn(mc.Groups[4].Value);
            return new RefRange(sheet, 1, c1, CellRef.MaxRow, c2,
                true, mc.Groups[1].Value == "$", true, mc.Groups[3].Value == "$");
        }

        if (WholeRowPattern.Match(token) is { Success: true } mr)
        {
            var r1 = int.Parse(mr.Groups[2].Value);
            var r2 = int.Parse(mr.Groups[4].Value);
            return new RefRange(sheet, r1, 1, r2, CellRef.MaxColumn,
                mr.Groups[1].Value == "$", true, mr.Groups[3].Value == "$", true);
        }

        var parts = token.Split(':', 2);
        if (!TryParseCellPart(parts[0], out var r1c, out var absR1, out var absC1))
        {
            return null;
        }
        var r2c = r1c;
        var absR2 = absR1;
        var absC2 = absC1;
        if (parts.Length == 2 && !TryParseCellPart(parts[1], out r2c, out absR2, out absC2))
        {
            return null;
        }
        return new RefRange(sheet, r1c.Row, r1c.Column, r2c.Row, r2c.Column, absR1, absC1, absR2, absC2);
    }

    private static bool TryParseCellPart(string text, out CellRef cell, out bool absRow, out bool absColumn)
    {
        cell = default;
        absRow = absColumn = false;
        var m = CellPartPattern.Match(text);
        if (!m.Success)
        {
            return false;
        }
        var column = 0;
        foreach (var ch in m.Groups[2].Value.ToUpperInvariant())
        {
            column = column * 26 + (ch - 'A' + 1);
        }
        var row = int.Parse(m.Groups[4].Value);
        if (row > CellRef.MaxRow || column > CellRef.MaxColumn)
        {
            return false;
        }
        cell = new CellRef(row, column);
        absColumn = m.Groups[1].Value == "$";
        absRow = m.Groups[3].Value == "$";
        return true;
    }
}
