using OfficeDotNetMCP.Infrastructure.Io;
using System.Globalization;
using System.Text;
using System.Text.Json;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Excel;

/// <summary>
/// Stage 3.5: objects in file mode - tables (ListObjects), comments (legacy notes with VML
/// shapes) and hyperlinks. Charts/images/pivots are live-only: their binary parts are not
/// produced here.
/// </summary>
public sealed partial class OpenXmlWorkbookService
{
    private const string DefaultTableStyle = "TableStyleMedium2";
    private const string DefaultCommentAuthor = "OfficeDotNetMCP";

    public TableInfo CreateTable(string path, string sheet, string range, string? name = null, bool hasHeader = true, string? style = null)
    {
        var bounds = RangeRef.Parse(range);
        var styleName = style ?? DefaultTableStyle;
        ValidateTableStyle(styleName);
        if (name is not null)
        {
            ExcelName.Validate(name);
        }

        var full = paths.ValidateExistingFile(path);
        return AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var wsPart = GetWorksheetPart(doc, sheet, path);
            EnsureSheetEditable(wsPart);
            var worksheet = wsPart.Worksheet!;
            var sheetData = EnsureSheetData(wsPart);
            var sheetLabel = SheetNameOf(doc, wsPart);

            foreach (var existing in TablesOnSheet(wsPart))
            {
                if (Overlaps(RangeRef.Parse(existing.Reference!.Value!), bounds))
                {
                    throw OfficeMcpException.InvalidData($"диапазон пересекается с таблицей '{existing.Name}'");
                }
            }

            // Before inserting a header, bounds describes exactly the original data.
            ArrayIndex.Build(wsPart).EnsureVacant(bounds);
            foreach (var merge in worksheet.Descendants<MergeCell>())
            {
                if (merge.Reference?.Value is { } reference && Overlaps(bounds, RangeRef.Parse(reference)))
                {
                    throw OfficeMcpException.InvalidData(
                        $"таблица пересекает объединение {reference}; разъедините ячейки или используйте Live-режим");
                }
            }

            var changes = new WorkbookChanges();
            RangeRef? headerShiftBand = null;
            if (!hasHeader)
            {
                if (bounds.End.Row >= CellRef.MaxRow)
                {
                    throw OfficeMcpException.InvalidRange(range, "вставка строки заголовков выходит за пределы листа");
                }

                var sortEdits = CheckBandEdit(wsPart, changes, rows: true, insert: true, start: bounds.Start.Row, count: 1);
                headerShiftBand = AffectedBand(wsPart, rows: true, start: bounds.Start.Row, count: 1, insert: true);
                ShiftCells(sheetData, rows: true, insert: true, start: bounds.Start.Row, count: 1);
                ShiftMerges(worksheet, rows: true, insert: true, start: bounds.Start.Row, count: 1);
                ApplyBandEdit(wsPart, sortEdits, rows: true, insert: true, start: bounds.Start.Row, count: 1);
                bounds = new RangeRef(bounds.Start, new CellRef(bounds.End.Row + 1, bounds.End.Column));
            }

            var taken = CollectWorkbookNames(doc);
            var tableName = name ?? GenerateTableName(taken);
            if (taken.Contains(tableName))
            {
                throw OfficeMcpException.InvalidName(tableName, "имя уже занято таблицей или именем диапазона");
            }

            var sharedStrings = doc.WorkbookPart!.SharedStringTablePart?.SharedStringTable;
            var headers = ReadTableHeaders(sheetData, sharedStrings, bounds, hasHeader);
            for (var c = 0; c < headers.Length; c++)
            {
                var cellRef = new CellRef(bounds.Start.Row, bounds.Start.Column + c);
                WriteTextPreservingStyle(sheetData, cellRef, headers[c]);
            }

            var tableId = NextTableId(doc);
            var tablePart = wsPart.AddNewPart<TableDefinitionPart>();
            var table = new Table
            {
                Id = tableId,
                Name = tableName,
                DisplayName = tableName,
                Reference = bounds.Address,
                TotalsRowShown = false,
            };
            table.AppendChild(new AutoFilter { Reference = bounds.Address });
            var columns = new TableColumns { Count = (uint)headers.Length };
            for (var c = 0; c < headers.Length; c++)
            {
                columns.AppendChild(new TableColumn { Id = (uint)(c + 1), Name = headers[c] });
            }

            table.AppendChild(columns);
            table.AppendChild(new TableStyleInfo { Name = styleName, ShowRowStripes = true });
            tablePart.Table = table;

            var tableParts = worksheet.GetFirstChild<TableParts>();
            if (tableParts is null)
            {
                tableParts = new TableParts();
                InsertBefore(worksheet, tableParts, typeof(ExtensionList));
            }

            tableParts.AppendChild(new TablePart { Id = wsPart.GetIdOfPart(tablePart) });
            tableParts.Count = (uint)tableParts.ChildElements.Count;

            worksheet.Save();
            changes.AddRange(sheetLabel, bounds);
            if (headerShiftBand is { } headerBand)
            {
                changes.AddRange(sheetLabel, headerBand);
            }

            FinishChanges(doc, changes);
            return DescribeTable(sheetLabel, table);
        });
    }

    public TableInfo[] ListTables(string path, string? sheet = null)
    {
        var full = paths.ValidateExistingFile(path);
        using var doc = OpenRead(full);
        if (sheet is not null && !doc.WorkbookPart!.Workbook!.Descendants<Sheet>()
            .Any(s => string.Equals(s.Name?.Value, sheet, StringComparison.OrdinalIgnoreCase)))
        {
            throw OfficeMcpException.SheetNotFound(sheet, path);
        }

        var result = new List<TableInfo>();
        foreach (var wsPart in doc.WorkbookPart!.WorksheetParts)
        {
            var sheetLabel = SheetNameOf(doc, wsPart);
            if (sheet is not null && !string.Equals(sheetLabel, sheet, StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            foreach (var table in TablesOnSheet(wsPart))
            {
                result.Add(DescribeTable(sheetLabel, table));
            }
        }

        return [.. result];
    }

    public TableInfo AddTableRow(string path, string table, JsonElement[]? values = null)
    {
        var full = paths.ValidateExistingFile(path);
        return AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var (wsPart, tablePart, definition) = FindTable(doc, table);
            EnsureSheetEditable(wsPart);
            var columns = definition.TableColumns!.Elements<TableColumn>().ToArray();
            if (values is not null && values.Length != columns.Length)
            {
                throw OfficeMcpException.InvalidData($"ожидается {columns.Length} значений (по числу столбцов таблицы), получено {values.Length}");
            }

            var bounds = RangeRef.Parse(definition.Reference!.Value!);
            var sheetData = EnsureSheetData(wsPart);
            var hasTotals = definition.TotalsRowCount?.Value > 0;
            var targetRow = hasTotals ? bounds.End.Row : bounds.End.Row + 1;
            if (targetRow > CellRef.MaxRow)
            {
                throw OfficeMcpException.InvalidRange(definition.Reference!.Value!, "новая строка выходит за пределы листа");
            }

            var newRowBounds = RangeRef.FromDimensions(new CellRef(targetRow, bounds.Start.Column), 1, columns.Length);
            var changes = new WorkbookChanges();
            RangeRef? totalsShiftBand = null;
            if (hasTotals)
            {
                // Make room above the totals row; the totals formula moves down intact and the table grows.
                var sortEdits = CheckBandEdit(wsPart, changes, rows: true, insert: true, start: bounds.End.Row, count: 1, growingTable: definition);
                totalsShiftBand = AffectedBand(wsPart, rows: true, start: bounds.End.Row, count: 1, insert: true);
                ShiftCells(sheetData, rows: true, insert: true, start: bounds.End.Row, count: 1);
                ShiftMerges(wsPart.Worksheet!, rows: true, insert: true, start: bounds.End.Row, count: 1);
                ApplyBandEdit(wsPart, sortEdits, rows: true, insert: true, start: bounds.End.Row, count: 1, growingTable: definition);
            }
            else
            {
                CheckAddRowTarget(wsPart, sheetData, newRowBounds, definition);
                // Only this table grows. Other sheet objects keep their coordinates.
                var sortEdits = PlanSortEdits(OwnerSortStates(definition), rows: true, insert: true,
                    start: targetRow, end: targetRow, count: 1, growingTable: definition, removedFilter: null);
                foreach (var edit in sortEdits) edit();
            }

            for (var c = 0; c < columns.Length; c++)
            {
                var value = values is null ? null : JsonCell.ToClr(values[c]);
                var cellRef = new CellRef(targetRow, bounds.Start.Column + c);
                var existing = FindCell(sheetData, cellRef);
                var cell = BuildCell(cellRef.Address, value);
                if (existing?.StyleIndex is not null)
                {
                    cell.StyleIndex = (UInt32Value)existing.StyleIndex.Value;
                }

                UpsertCell(sheetData, cellRef, cell);
            }

            var grown = new RangeRef(bounds.Start, new CellRef(bounds.End.Row + 1, bounds.End.Column));
            definition.Reference = grown.Address;
            if (definition.GetFirstChild<AutoFilter>() is { } autoFilter)
            {
                // The filter spans header + data only; a totals row stays outside it.
                var filterEnd = hasTotals ? grown.End.Row - 1 : grown.End.Row;
                autoFilter.Reference = new RangeRef(grown.Start, new CellRef(filterEnd, grown.End.Column)).Address;
            }

            definition.Save();
            wsPart.Worksheet!.Save();
            var sheetName = SheetNameOf(doc, wsPart);
            changes.AddRange(sheetName, newRowBounds);
            if (totalsShiftBand is { } totalsBand)
            {
                changes.AddRange(sheetName, totalsBand);
            }

            FinishChanges(doc, changes);
            return DescribeTable(sheetName, definition);
        });
    }

    public bool SetComment(string path, string sheet, string cell, string? text, string? author = null)
    {
        var cellRef = CellRef.Parse(cell);
        var full = paths.ValidateExistingFile(path);
        return AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var wsPart = GetWorksheetPart(doc, sheet, path);
            EnsureSheetEditable(wsPart);
            var worksheet = wsPart.Worksheet!;
            var commentsPart = wsPart.WorksheetCommentsPart;

            if (string.IsNullOrEmpty(text))
            {
                if (commentsPart is null)
                {
                    return false;
                }

                var list = commentsPart.Comments?.GetFirstChild<CommentList>();
                var comment = list?.Elements<Comment>()
                    .FirstOrDefault(c => string.Equals(c.Reference?.Value, cellRef.Address, StringComparison.OrdinalIgnoreCase));
                if (comment is null)
                {
                    return false;
                }

                comment.Remove();
                if (list!.ChildElements.Count == 0)
                {
                    wsPart.DeletePart(commentsPart);
                }
                else
                {
                    commentsPart.Comments!.Save();
                }

                UpdateNoteShape(wsPart, cellRef, remove: true);
                worksheet.Save();
                return false;
            }

            commentsPart ??= wsPart.AddNewPart<WorksheetCommentsPart>();
            var comments = commentsPart.Comments ??= new Comments();
            var authors = comments.GetFirstChild<Authors>();
            if (authors is null)
            {
                authors = new Authors();
                comments.InsertAt(authors, 0);
            }

            var authorName = string.IsNullOrEmpty(author) ? DefaultCommentAuthor : author;
            uint authorId = 0;
            var found = false;
            foreach (var a in authors.Elements<Author>())
            {
                if (string.Equals(a.Text, authorName, StringComparison.Ordinal))
                {
                    found = true;
                    break;
                }

                authorId++;
            }

            if (!found)
            {
                authors.AppendChild(new Author { Text = authorName });
            }

            var commentList = comments.GetFirstChild<CommentList>();
            if (commentList is null)
            {
                commentList = new CommentList();
                comments.AppendChild(commentList);
            }

            var existingComment = commentList.Elements<Comment>()
                .FirstOrDefault(c => string.Equals(c.Reference?.Value, cellRef.Address, StringComparison.OrdinalIgnoreCase));
            if (existingComment is not null)
            {
                existingComment.AuthorId = authorId;
                existingComment.RemoveAllChildren<CommentText>();
                existingComment.AppendChild(new CommentText(new Text(text)));
            }
            else
            {
                var newComment = new Comment { Reference = cellRef.Address, AuthorId = authorId };
                newComment.AppendChild(new CommentText(new Text(text)));
                var next = commentList.Elements<Comment>()
                    .FirstOrDefault(c => CommentSortKey(c.Reference!.Value!) > CommentSortKey(cellRef.Address));
                if (next is null)
                {
                    commentList.AppendChild(newComment);
                }
                else
                {
                    commentList.InsertBefore(newComment, next);
                }
            }

            comments.Save();
            UpdateNoteShape(wsPart, cellRef, remove: false);
            worksheet.Save();
            return true;
        });
    }

    public CommentInfo[] GetComments(string path, string? sheet = null)
    {
        var full = paths.ValidateExistingFile(path);
        using var doc = OpenRead(full);
        if (sheet is not null && !doc.WorkbookPart!.Workbook!.Descendants<Sheet>()
            .Any(s => string.Equals(s.Name?.Value, sheet, StringComparison.OrdinalIgnoreCase)))
        {
            throw OfficeMcpException.SheetNotFound(sheet, path);
        }

        var result = new List<CommentInfo>();
        foreach (var wsPart in doc.WorkbookPart!.WorksheetParts)
        {
            var sheetLabel = SheetNameOf(doc, wsPart);
            if (sheet is not null && !string.Equals(sheetLabel, sheet, StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            var comments = wsPart.WorksheetCommentsPart?.Comments;
            if (comments is null)
            {
                continue;
            }

            var authors = comments.GetFirstChild<Authors>()?.Elements<Author>().ToArray() ?? [];
            foreach (var comment in comments.GetFirstChild<CommentList>()?.Elements<Comment>() ?? [])
            {
                var authorId = comment.AuthorId?.Value ?? 0;
                var authorName = authorId < authors.Length ? authors[authorId].Text : string.Empty;
                var text = comment.CommentText?.InnerText ?? string.Empty;
                result.Add(new CommentInfo(sheetLabel, comment.Reference!.Value!, authorName, text));
            }
        }

        return [.. result];
    }

    public bool SetHyperlink(string path, string sheet, string cell, string? url, string? display = null, string? tooltip = null)
    {
        var cellRef = CellRef.Parse(cell);
        var full = paths.ValidateExistingFile(path);
        return AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var wsPart = GetWorksheetPart(doc, sheet, path);
            EnsureSheetEditable(wsPart);
            var worksheet = wsPart.Worksheet!;
            var sheetData = EnsureSheetData(wsPart);

            var hyperlinks = worksheet.GetFirstChild<Hyperlinks>();
            var existing = hyperlinks?.Elements<Hyperlink>()
                .FirstOrDefault(h => string.Equals(h.Reference?.Value, cellRef.Address, StringComparison.OrdinalIgnoreCase));
            if (existing is not null)
            {
                // Excel shares one relationship between cells with the same target: only the last
                // user of the relId may delete it, otherwise the other cells keep a dangling r:id.
                if (existing.Id?.Value is { Length: > 0 } relId
                    && !hyperlinks!.Elements<Hyperlink>().Any(h => !ReferenceEquals(h, existing) && h.Id?.Value == relId))
                {
                    wsPart.DeleteReferenceRelationship(relId);
                }

                existing.Remove();
            }

            if (string.IsNullOrEmpty(url))
            {
                if (hyperlinks is not null && hyperlinks.ChildElements.Count == 0)
                {
                    hyperlinks.Remove();
                }

                worksheet.Save();
                return false;
            }

            Hyperlink hyperlink;
            if (url.StartsWith('#'))
            {
                var location = url[1..];
                if (location.Length == 0)
                {
                    throw OfficeMcpException.InvalidData("внутренняя ссылка '#' не содержит адреса");
                }

                hyperlink = new Hyperlink { Reference = cellRef.Address, Location = location };
            }
            else
            {
                if (!Uri.TryCreate(url, UriKind.Absolute, out var uri))
                {
                    throw OfficeMcpException.InvalidData($"некорректный URL: '{url}'");
                }

                var relationship = wsPart.AddHyperlinkRelationship(uri, true);
                hyperlink = new Hyperlink { Reference = cellRef.Address, Id = relationship.Id };
            }

            if (tooltip is not null)
            {
                hyperlink.Tooltip = tooltip;
            }

            if (display is not null)
            {
                hyperlink.Display = display;
            }

            if (hyperlinks is null)
            {
                hyperlinks = new Hyperlinks();
                InsertBefore(worksheet, hyperlinks,
                    typeof(PrintOptions), typeof(PageMargins), typeof(PageSetup), typeof(HeaderFooter),
                    typeof(RowBreaks), typeof(ColumnBreaks), typeof(CustomProperties), typeof(CellWatches),
                    typeof(IgnoredErrors), typeof(Drawing), typeof(LegacyDrawing), typeof(Picture),
                    typeof(OleObjects), typeof(TableParts), typeof(ExtensionList));
            }

            hyperlinks.AppendChild(hyperlink);

            // Without an explicit caption, keep whatever the cell already holds (formula, number, boolean);
            // only an empty cell gets the URL substituted as text. An explicit caption is always literal.
            var current = FindCell(sheetData, cellRef);
            var hasContent = current is not null
                && (current.CellFormula is not null || current.CellValue is not null || current.InlineString is not null);
            var text = display ?? (hasContent ? null : url.StartsWith('#') ? url[1..] : url);
            var textChanged = false;
            if (!string.IsNullOrEmpty(text))
            {
                // R20-08: a caption (or the URL substituted into an empty cell) must not rebuild an array member.
                EnsureArrayEditAllowed(wsPart, new RangeRef(cellRef, cellRef));
                WriteTextPreservingStyle(sheetData, cellRef, text);
                textChanged = true;
            }

            worksheet.Save();
            if (textChanged)
            {
                var changes = new WorkbookChanges();
                changes.AddCell(SheetNameOf(doc, wsPart), cellRef.Address);
                FinishChanges(doc, changes);
            }

            return true;
        });
    }

    private static void ValidateTableStyle(string style)
    {
        if (!System.Text.RegularExpressions.Regex.IsMatch(style, "^TableStyle(Light|Medium|Dark)\\d+$"))
        {
            throw OfficeMcpException.InvalidData($"неизвестный стиль таблицы '{style}' (ожидается TableStyleLight/Medium/Dark + номер)");
        }
    }

    private static IEnumerable<Table> TablesOnSheet(WorksheetPart wsPart) =>
        wsPart.TableDefinitionParts.Select(p => p.Table).Where(t => t is not null)!;

    private static HashSet<string> CollectWorkbookNames(SpreadsheetDocument doc)
    {
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var wsPart in doc.WorkbookPart!.WorksheetParts)
        {
            foreach (var table in TablesOnSheet(wsPart))
            {
                if (table.Name?.Value is { } tableName)
                {
                    names.Add(tableName);
                }
            }
        }

        foreach (var definedName in doc.WorkbookPart!.Workbook!.GetFirstChild<DefinedNames>()?.Elements<DefinedName>() ?? [])
        {
            if (definedName.Name?.Value is { } name)
            {
                names.Add(name);
            }
        }

        return names;
    }

    private static string GenerateTableName(HashSet<string> taken)
    {
        for (var i = 1; ; i++)
        {
            var candidate = $"Table{i}";
            if (!taken.Contains(candidate))
            {
                return candidate;
            }
        }
    }

    private static uint NextTableId(SpreadsheetDocument doc)
    {
        uint max = 0;
        foreach (var wsPart in doc.WorkbookPart!.WorksheetParts)
        {
            foreach (var table in TablesOnSheet(wsPart))
            {
                max = Math.Max(max, table.Id?.Value ?? 0);
            }
        }

        return max + 1;
    }

    private static string[] ReadTableHeaders(SheetData sheetData, SharedStringTable? sharedStrings, RangeRef bounds, bool hasHeader)
    {
        var headers = new string[bounds.ColumnCount];
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (var c = 0; c < headers.Length; c++)
        {
            var header = string.Empty;
            if (hasHeader)
            {
                var cell = FindCell(sheetData, new CellRef(bounds.Start.Row, bounds.Start.Column + c));
                if (cell?.CellFormula is not null)
                {
                    throw OfficeMcpException.InvalidData(
                        $"заголовок {cell.CellReference} содержит формулу; передайте hasHeader=false или используйте Live-режим");
                }

                header = cell is null ? string.Empty : Convert.ToString(ReadValue(cell, sharedStrings), CultureInfo.InvariantCulture) ?? string.Empty;
            }

            if (header.Length == 0)
            {
                header = $"Column{c + 1}";
            }

            var unique = header;
            for (var suffix = 2; !seen.Add(unique); suffix++)
            {
                unique = $"{header}{suffix}";
            }

            headers[c] = unique;
        }

        return headers;
    }

    private static void WriteTextPreservingStyle(SheetData sheetData, CellRef cellRef, string text)
    {
        var existing = FindCell(sheetData, cellRef);
        var cell = BuildCell(cellRef.Address, new LiteralText(text));
        if (existing?.StyleIndex is not null)
        {
            cell.StyleIndex = (UInt32Value)existing.StyleIndex.Value;
        }

        UpsertCell(sheetData, cellRef, cell);
    }

    private static void ShiftTable(Table table, int rows)
    {
        var bounds = RangeRef.Parse(table.Reference!.Value!);
        var shifted = new RangeRef(
            new CellRef(bounds.Start.Row + rows, bounds.Start.Column),
            new CellRef(bounds.End.Row + rows, bounds.End.Column));
        table.Reference = shifted.Address;
        if (table.GetFirstChild<AutoFilter>() is { } autoFilter)
        {
            autoFilter.Reference = shifted.Address;
        }

        table.Save();
    }

    private static (WorksheetPart WsPart, TableDefinitionPart TablePart, Table Table) FindTable(SpreadsheetDocument doc, string name)
    {
        foreach (var wsPart in doc.WorkbookPart!.WorksheetParts)
        {
            foreach (var tablePart in wsPart.TableDefinitionParts)
            {
                if (string.Equals(tablePart.Table?.Name?.Value, name, StringComparison.OrdinalIgnoreCase))
                {
                    return (wsPart, tablePart, tablePart.Table!);
                }
            }
        }

        throw OfficeMcpException.InvalidData($"таблица '{name}' не найдена в книге");
    }

    private static TableInfo DescribeTable(string sheet, Table table)
    {
        var columns = table.TableColumns?.Elements<TableColumn>().Select(c => c.Name?.Value ?? string.Empty).ToArray() ?? [];
        return new TableInfo(sheet, table.Name!.Value!, table.Reference!.Value!, columns, table.TableStyleInfo?.Name?.Value);
    }

    private static string SheetNameOf(SpreadsheetDocument doc, WorksheetPart wsPart) =>
        doc.WorkbookPart!.Workbook!.Descendants<Sheet>()
            .First(s => s.Id?.Value == doc.WorkbookPart.GetIdOfPart(wsPart)).Name!.Value!;

    private static long CommentSortKey(string reference)
    {
        var cell = CellRef.Parse(reference);
        return (long)cell.Row * CellRef.MaxColumn + cell.Column;
    }

    private static void InsertBefore(OpenXmlElement parent, OpenXmlElement child, params Type[] laterTypes)
    {
        var anchor = FirstChildAfter(parent, laterTypes);
        if (anchor is null)
        {
            parent.AppendChild(child);
        }
        else
        {
            parent.InsertBefore(child, anchor);
        }
    }
}
