using System.Globalization;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeDotNetMCP.Infrastructure.Office;

namespace OfficeDotNetMCP.Infrastructure.Excel;

/// <summary>CODE_REVIEW_18 R18-05: a note edit touches only its own VML Note shape. The notes VML part is
/// resolved through LegacyDrawing.Id (never the header/footer part), foreign shapes and relationships are
/// preserved, and the part is removed only when no shape remains. Multiple Note shapes for one cell fail.</summary>
public sealed partial class OpenXmlWorkbookService
{
    private static readonly XNamespace VmlNs = "urn:schemas-microsoft-com:vml";
    private static readonly XNamespace OfficeNs = "urn:schemas-microsoft-com:office:office";
    private static readonly XNamespace ExcelNs = "urn:schemas-microsoft-com:office:excel";

    private const string NoteVmlBase =
        "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\">" +
        "<o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"1\"/></o:shapelayout>" +
        "<v:shapetype id=\"_x0000_t202\" coordsize=\"21600,21600\" o:spt=\"202\" path=\"m,l,21600r21600,l21600,xe\">" +
        "<v:stroke joinstyle=\"miter\"/><v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/></v:shapetype></xml>";

    private static VmlDrawingPart? NoteVmlPart(WorksheetPart part)
    {
        var legacy = part.Worksheet!.GetFirstChild<LegacyDrawing>();
        return legacy?.Id?.Value is { Length: > 0 } id && part.GetPartById(id) is VmlDrawingPart vml ? vml : null;
    }

    /// <summary>Creates/updates (remove=false) or deletes (remove=true) the single Note shape anchored at
    /// <paramref name="cell"/>, leaving every other shape, type and relationship in the part intact.</summary>
    private static void UpdateNoteShape(WorksheetPart part, CellRef cell, bool remove)
    {
        var worksheet = part.Worksheet!;
        var vml = NoteVmlPart(part);
        if (remove && vml is null)
        {
            return;
        }

        XDocument xml;
        var legacy = worksheet.GetFirstChild<LegacyDrawing>();
        if (vml is null)
        {
            vml = part.AddNewPart<VmlDrawingPart>();
            xml = XDocument.Parse(NoteVmlBase);
            if (legacy is null)
            {
                legacy = new LegacyDrawing();
                InsertBefore(worksheet, legacy,
                    typeof(LegacyDrawingHeaderFooter), typeof(Picture), typeof(OleObjects),
                    typeof(TableParts), typeof(ExtensionList));
            }

            legacy.Id = part.GetIdOfPart(vml);
        }
        else
        {
            using var read = vml.GetStream(FileMode.Open);
            xml = XDocument.Load(read);
        }

        var row0 = cell.Row - 1;
        var col0 = cell.Column - 1;
        var matches = xml.Descendants(VmlNs + "shape")
            .Where(s => s.Elements(ExcelNs + "ClientData").Any(cd =>
                (string?)cd.Attribute("ObjectType") == "Note"
                && (int?)cd.Element(ExcelNs + "Row") == row0
                && (int?)cd.Element(ExcelNs + "Column") == col0))
            .ToList();

        if (matches.Count > 1)
        {
            throw OfficeMcpException.InvalidData(
                $"ячейке {cell.Address} соответствует несколько фигур заметок; выполните операцию в Live-режиме");
        }

        if (remove)
        {
            foreach (var match in matches)
            {
                match.Remove();
            }

            if (!xml.Descendants(VmlNs + "shape").Any())
            {
                legacy?.Remove();
                part.DeletePart(vml);
                return;
            }
        }
        else if (matches.Count == 1)
        {
            SetNoteAnchor(matches[0], cell);
        }
        else
        {
            xml.Root!.Add(NewNoteShape(xml, cell));
        }

        using var write = vml.GetStream(FileMode.Create);
        xml.Save(write);
    }

    private static void SetNoteAnchor(XElement shape, CellRef cell)
    {
        var client = shape.Elements(ExcelNs + "ClientData").First(cd => (string?)cd.Attribute("ObjectType") == "Note");
        client.SetElementValue(ExcelNs + "Row", cell.Row - 1);
        client.SetElementValue(ExcelNs + "Column", cell.Column - 1);
        client.SetElementValue(ExcelNs + "Anchor", NoteAnchor(cell));
    }

    private static string NoteAnchor(CellRef cell)
    {
        var row0 = cell.Row - 1;
        return string.Create(CultureInfo.InvariantCulture,
            $"{cell.Column}, 15, {row0}, 10, {cell.Column + 2}, 15, {row0 + 4}, 2");
    }

    private static XElement NewNoteShape(XDocument xml, CellRef cell)
    {
        var row0 = cell.Row - 1;
        var col0 = cell.Column - 1;
        var nextId = xml.Descendants(VmlNs + "shape")
            .Select(s => (string?)s.Attribute("id"))
            .Where(id => id is not null && id.StartsWith("_x0000_s", StringComparison.Ordinal))
            .Select(id => int.TryParse(id!["_x0000_s".Length..], NumberStyles.Integer, CultureInfo.InvariantCulture, out var n) ? n : 1024)
            .DefaultIfEmpty(1024)
            .Max() + 1;

        var shape = new XElement(VmlNs + "shape",
            new XAttribute("id", $"_x0000_s{nextId}"),
            new XAttribute("type", "#_x0000_t202"),
            new XAttribute("style", string.Create(CultureInfo.InvariantCulture,
                $"position:absolute;margin-left:{col0 * 48}pt;margin-top:{row0 * 15}pt;width:144pt;height:84pt;z-index:{nextId - 1024};visibility:hidden")),
            new XAttribute("fillcolor", "#ffffe1"),
            new XAttribute(OfficeNs + "insetmode", "auto"),
            new XElement(VmlNs + "fill", new XAttribute("color2", "#ffffe1")),
            new XElement(VmlNs + "shadow", new XAttribute("on", "t"), new XAttribute("color", "black"), new XAttribute("obscured", "t")),
            new XElement(VmlNs + "path", new XAttribute(OfficeNs + "connecttype", "none")),
            new XElement(VmlNs + "textbox", new XAttribute("style", "mso-direction-alt:auto"),
                new XElement("div", new XAttribute("style", "text-align:left"))),
            new XElement(ExcelNs + "ClientData", new XAttribute("ObjectType", "Note"),
                new XElement(ExcelNs + "MoveWithCells"),
                new XElement(ExcelNs + "SizeWithCells"),
                new XElement(ExcelNs + "Anchor", NoteAnchor(cell)),
                new XElement(ExcelNs + "AutoFill", "False"),
                new XElement(ExcelNs + "Row", row0),
                new XElement(ExcelNs + "Column", col0)));
        return shape;
    }
}
