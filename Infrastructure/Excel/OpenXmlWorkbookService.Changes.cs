using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Excel;

/// <summary>CODE_REVIEW_17 R18-01/R17-01/R17-02: a single completion path for every workbook edit.
/// Each operation records what it changed (ranges, cells, names, sheet order, a copy's source/clone)
/// and calls <see cref="FinishChanges"/> once before returning. FinishChanges validates shared
/// formulas, runs the dependency graph a single time to drop stale caches, marks full recalc and
/// saves the workbook. A pure formatting change or a no-op records nothing and skips the graph and
/// the recalc mark, preserving independent caches.</summary>
public sealed partial class OpenXmlWorkbookService
{
    private sealed class WorkbookChanges
    {
        public HashSet<(string Sheet, string Cell)> Cells { get; } = new();
        public HashSet<(string Sheet, RangeRef Range)> Ranges { get; } = new();
        public HashSet<NameKey> Names { get; } = new();

        /// <summary>Set for rename/copy/reorder so the graph runs even without cell/name seeds.</summary>
        public bool Structural { get; set; }

        public string? CopySource { get; set; }
        public string? CopyClone { get; set; }
        public IReadOnlyList<string>? OrderBefore { get; set; }
        public IReadOnlyList<string>? OrderAfter { get; set; }

        public bool IsEmpty => Cells.Count == 0 && Ranges.Count == 0 && Names.Count == 0
            && CopySource is null && !Structural;

        public void AddCell(string sheet, string cell) => Cells.Add((sheet, cell));
        public void AddRange(string sheet, RangeRef range) => Ranges.Add((sheet, range));
    }

    private static void FinishChanges(SpreadsheetDocument doc, WorkbookChanges changes)
    {
        EnsureSharedFormulasIntact(doc);
        if (changes.IsEmpty)
        {
            return;
        }

        var workbookPart = doc.WorkbookPart!;
        var current = workbookPart.Workbook!.Descendants<Sheet>().Select(s => s.Name!.Value!).ToList();
        var seeds = new StaleSeeds();
        foreach (var cell in changes.Cells)
        {
            seeds.Cells.Add(cell);
        }

        foreach (var range in changes.Ranges)
        {
            seeds.Ranges.Add(range);
        }

        foreach (var name in changes.Names)
        {
            seeds.Names.Add(name);
        }

        if (changes.CopySource is { } source && changes.CopyClone is { } clone)
        {
            SeedCopyBindingChanges(workbookPart, source, clone, seeds, current);
        }

        var before = changes.OrderBefore ?? current;
        var after = changes.OrderAfter
            ?? ((changes.Structural || changes.CopySource is not null) ? current : null);
        InvalidateDependentCaches(workbookPart, seeds, before, "", [], sheetOrderAfter: after);
        MarkFullRecalcOnLoad(workbookPart);
        workbookPart.Workbook!.Save();
    }

    /// <summary>R17-02: a copied sheet does not carry the source's local names, so an unqualified
    /// name in a clone formula binds to the global definition (or none) instead of the source local.
    /// Seed every clone formula whose unqualified name had a local definition on the source so its
    /// cache — and its dependents' caches — are dropped until recalc. Global-only bindings are left
    /// untouched because they resolve identically on source and clone.</summary>
    private static void SeedCopyBindingChanges(
        WorkbookPart workbookPart, string source, string clone, StaleSeeds seeds, IReadOnlyList<string> order)
    {
        var names = new Dictionary<NameKey, DefinedName>();
        foreach (var dn in workbookPart.Workbook!.Descendants<DefinedName>())
        {
            var scope = dn.LocalSheetId is { } id && (int)id.Value < order.Count ? order[(int)id.Value] : null;
            names[NameKey.Create(scope, dn.Name!.Value!)] = dn;
        }

        var sourceUpper = source.ToUpperInvariant();
        var sourceLocal = new HashSet<string>(
            names.Keys.Where(k => k.Scope == sourceUpper).Select(k => k.Name), StringComparer.OrdinalIgnoreCase);
        if (sourceLocal.Count == 0)
        {
            return;
        }

        var ctx = new ScanContext
        {
            SheetOrderBeforeDelete = order,
            CurrentSheets = new HashSet<string>(order, StringComparer.OrdinalIgnoreCase),
            Names = names,
            Tables = new Dictionary<string, TableSpan>(StringComparer.OrdinalIgnoreCase),
            DeletedTableNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase),
            DeletedSheetName = "",
            SheetOrderAfter = order,
        };

        var clonePart = GridSheets(workbookPart).First(x => x.Sheet.Name == clone).Part;
        foreach (var cell in clonePart.Worksheet!.Descendants<Cell>())
        {
            if (cell.CellFormula is not { } f || string.IsNullOrEmpty(f.Text)
                || string.IsNullOrEmpty(cell.CellReference?.Value))
            {
                continue;
            }

            FormulaRefs refs;
            try
            {
                refs = ScanFormulaRefs(f.Text, ctx, clone);
            }
            catch (OfficeMcpException)
            {
                continue;
            }

            if (refs.Names.Any(k => k.Scope is null && sourceLocal.Contains(k.Name)))
            {
                seeds.Cells.Add((clone, cell.CellReference!.Value!));
            }
        }
    }
}
