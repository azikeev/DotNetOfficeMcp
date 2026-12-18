using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeDotNetMCP.Infrastructure.Io;
using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Excel;

/// <summary>
/// Stage 3.1 (file mode): formula map and defined names from the .xlsx XML.
/// Formulas are returned as text with cached values - Open XML does not calculate;
/// Excel recalculates on load (FullCalculationOnLoad).
/// </summary>
public sealed partial class OpenXmlWorkbookService
{
    public ExcelPage<FormulaCell> GetFormulas(string path, string? sheet = null, long startIndex = 0, int maxResults = 2000)
    {
        var result = new PageBuilder<FormulaCell>(startIndex, maxResults);
        var full = paths.ValidateExistingFile(path);
        using var doc = OpenRead(full);
        var workbookPart = doc.WorkbookPart!;
        var sharedStrings = workbookPart.SharedStringTablePart?.SharedStringTable;

        var sheets = workbookPart.Workbook!.Descendants<Sheet>().ToList();
        if (sheet is not null)
        {
            var match = sheets.FirstOrDefault(s => string.Equals(s.Name, sheet, StringComparison.OrdinalIgnoreCase))
                ?? throw OfficeMcpException.SheetNotFound(sheet, Path.GetFileName(full));
            sheets = [match];
        }

        var selected = sheets.Select(s => s.Name!.Value!.ToUpperInvariant()).ToHashSet();
        foreach (var (sheetElement, worksheetPart) in GridSheets(workbookPart))
        {
            if (!selected.Contains(sheetElement.Name!.Value!.ToUpperInvariant()))
            {
                continue;
            }

            var sheetData = worksheetPart.Worksheet!.GetFirstChild<SheetData>();
            if (sheetData is null)
            {
                continue;
            }

            ValidateCellAddresses(worksheetPart);
            foreach (var cell in OrderedCells(sheetData))
            {
                if (cell.CellFormula is null || cell.CellReference is null)
                {
                    continue;
                }

                if (!result.Add(() => new FormulaCell(
                    sheetElement.Name!.Value!,
                    cell.CellReference.Value!,
                    "=" + cell.CellFormula.Text,
                    ReadValue(cell, sharedStrings)))) return result.Finish(true);
            }
        }

        return result.Finish();
    }

    private static IEnumerable<Cell> OrderedCells(SheetData data)
    {
        int previous = 0;
        foreach (var row in data.Elements<Row>())
        {
            // At most one row is buffered. Avoid sorting all matches before paging.
            var cells = row.Elements<Cell>().Select(c => (Cell: c, Pos: CellRef.Parse(c.CellReference!.Value!)));
            int current = 0;
            foreach (var entry in cells.OrderBy(x => x.Pos.Column))
            {
                if (entry.Pos.Row <= previous || (current != 0 && current != entry.Pos.Row))
                    throw OfficeMcpException.InvalidData($"Нарушен порядок строк у {entry.Pos.Address}. Восстановите книгу в Excel.");
                current = entry.Pos.Row;
                yield return entry.Cell;
            }
            if (current != 0) previous = current;
        }
    }

    public NamedRange[] ListNames(string path)
    {
        var full = paths.ValidateExistingFile(path);
        using var doc = OpenRead(full);
        var workbook = doc.WorkbookPart!.Workbook!;
        var definedNames = workbook.GetFirstChild<DefinedNames>();
        if (definedNames is null)
        {
            return [];
        }

        var sheets = workbook.Descendants<Sheet>().ToList();
        return definedNames.Elements<DefinedName>()
            .Select(dn => new NamedRange(
                dn.Name!.Value!,
                "=" + dn.Text,
                dn.LocalSheetId?.Value is { } index && index < sheets.Count ? sheets[(int)index].Name!.Value! : null))
            .ToArray();
    }

    public NamedRange DefineName(string path, string name, string refersTo, string? sheet = null)
    {
        ExcelName.Validate(name);
        var reference = ExcelName.NormalizeRefersTo(refersTo);
        var full = paths.ValidateExistingFile(path);
        FileLock.EnsureNotLocked(full);

        return AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var workbook = doc.WorkbookPart!.Workbook!;
            uint? localSheetId = null;
            if (sheet is not null)
            {
                var sheets = workbook.Descendants<Sheet>().ToList();
                var index = sheets.FindIndex(s => string.Equals(s.Name, sheet, StringComparison.OrdinalIgnoreCase));
                if (index < 0)
                {
                    throw OfficeMcpException.SheetNotFound(sheet, Path.GetFileName(full));
                }

                localSheetId = (uint)index;
            }

            var definedNames = workbook.GetFirstChild<DefinedNames>();
            if (definedNames is null)
            {
                definedNames = new DefinedNames();
                // Schema order: definedNames comes after sheets and before calcPr.
                var calc = workbook.GetFirstChild<CalculationProperties>();
                var sheetsElement = workbook.GetFirstChild<Sheets>();
                if (calc is not null)
                {
                    workbook.InsertBefore(definedNames, calc);
                }
                else if (sheetsElement is not null)
                {
                    workbook.InsertAfter(definedNames, sheetsElement);
                }
                else
                {
                    workbook.AppendChild(definedNames);
                }
            }

            var text = reference[1..]; // XML stores the reference without the leading '='.
            var existing = definedNames.Elements<DefinedName>()
                .FirstOrDefault(dn => string.Equals(dn.Name, name, StringComparison.OrdinalIgnoreCase)
                    && dn.LocalSheetId?.Value == localSheetId);
            if (existing is not null)
            {
                existing.Text = text;
            }
            else
            {
                var definedName = new DefinedName { Name = name, Text = text };
                if (localSheetId is { } scope)
                {
                    definedName.LocalSheetId = scope;
                }

                definedNames.Append(definedName);
            }

            var changes = new WorkbookChanges();
            changes.Names.Add(NameKey.Create(sheet, name));
            FinishChanges(doc, changes);
            return new NamedRange(name, reference, sheet);
        });
    }

    public void DeleteName(string path, string name, string? sheet = null)
    {
        var full = paths.ValidateExistingFile(path);
        FileLock.EnsureNotLocked(full);

        AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var workbook = doc.WorkbookPart!.Workbook!;
            uint? localSheetId = null;
            if (sheet is not null)
            {
                var sheets = workbook.Descendants<Sheet>().ToList();
                var index = sheets.FindIndex(s => string.Equals(s.Name, sheet, StringComparison.OrdinalIgnoreCase));
                if (index < 0)
                {
                    throw OfficeMcpException.SheetNotFound(sheet, Path.GetFileName(full));
                }

                localSheetId = (uint)index;
            }

            var definedNames = workbook.GetFirstChild<DefinedNames>();
            var existing = definedNames?.Elements<DefinedName>()
                .FirstOrDefault(dn => string.Equals(dn.Name, name, StringComparison.OrdinalIgnoreCase)
                    && dn.LocalSheetId?.Value == localSheetId)
                ?? throw OfficeMcpException.NameNotFound(sheet is null ? name : $"{sheet}!{name}");

            existing.Remove();
            if (definedNames is not null && !definedNames.HasChildren)
            {
                definedNames.Remove();
            }

            var changes = new WorkbookChanges();
            changes.Names.Add(NameKey.Create(sheet, name));
            FinishChanges(doc, changes);
        });
    }
}
