using System.Globalization;
using System.Text.Json;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeDotNetMCP.Infrastructure.Io;
using OfficeDotNetMCP.Infrastructure.Office;
using Ap = DocumentFormat.OpenXml.ExtendedProperties;
using Cp = DocumentFormat.OpenXml.CustomProperties;
using Vt = DocumentFormat.OpenXml.VariantTypes;

namespace OfficeDotNetMCP.Infrastructure.Word;

/// <summary>Core/app/custom document properties.</summary>
public sealed partial class OpenXmlDocumentService
{
    // -----------------------------------------------------------------------
    // Stage 4.5: metadata and comments
    // -----------------------------------------------------------------------

    private const string CustomPropertyFormatId = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}";

    public WordDocumentProperties GetProperties(string path)
    {
        var full = ValidateExisting(path);
        using var doc = OpenRead(full);
        return ReadProperties(doc);
    }

    public WordDocumentProperties SetProperties(string path, WordPropertiesSpec spec)
    {
        var full = ValidateExisting(path);
        EnsureNotWordLocked(full);
        if (spec.Custom is not null)
        {
            foreach (var name in spec.Custom.Keys)
            {
                DocumentPropertyValues.ValidateName(name);
            }
        }

        return AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var core = doc.PackageProperties;
            if (spec.Title is not null) core.Title = DocumentPropertyValues.NormalizeString(spec.Title);
            if (spec.Subject is not null) core.Subject = DocumentPropertyValues.NormalizeString(spec.Subject);
            if (spec.Author is not null) core.Creator = DocumentPropertyValues.NormalizeString(spec.Author);
            if (spec.Keywords is not null) core.Keywords = DocumentPropertyValues.NormalizeString(spec.Keywords);
            if (spec.Description is not null) core.Description = DocumentPropertyValues.NormalizeString(spec.Description);
            if (spec.Category is not null) core.Category = DocumentPropertyValues.NormalizeString(spec.Category);

            if (spec.Company is not null || spec.Manager is not null)
            {
                SetAppProperties(doc, spec.Company, spec.Manager);
            }

            if (spec.Custom is { Count: > 0 })
            {
                SetCustomProperties(doc, spec.Custom);
            }

            return ReadProperties(doc);
        }, word: true);
    }

    private static WordDocumentProperties ReadProperties(WordprocessingDocument doc)
    {
        var core = doc.PackageProperties;
        var app = doc.ExtendedFilePropertiesPart?.Properties;

        var custom = new Dictionary<string, object?>();
        if (doc.CustomFilePropertiesPart?.Properties is { } customProps)
        {
            foreach (var property in customProps.Elements<Cp.CustomDocumentProperty>())
            {
                if (property.Name?.Value is { } name)
                {
                    custom[name] = ReadCustomValue(property);
                }
            }
        }

        return new WordDocumentProperties(
            DocumentPropertyValues.NormalizeString(core.Title),
            DocumentPropertyValues.NormalizeString(core.Subject),
            DocumentPropertyValues.NormalizeString(core.Creator),
            DocumentPropertyValues.NormalizeString(core.Keywords),
            DocumentPropertyValues.NormalizeString(core.Description),
            DocumentPropertyValues.NormalizeString(core.Category),
            DocumentPropertyValues.NormalizeString(app?.Company?.Text),
            DocumentPropertyValues.NormalizeString(app?.Manager?.Text),
            DocumentPropertyValues.NormalizeString(core.LastModifiedBy),
            core.Created is { } created ? DocumentPropertyValues.ToIso(created) : null,
            core.Modified is { } modified ? DocumentPropertyValues.ToIso(modified) : null,
            custom);
    }

    private static void SetAppProperties(WordprocessingDocument doc, string? company, string? manager)
    {
        var part = doc.ExtendedFilePropertiesPart ?? doc.AddExtendedFilePropertiesPart();
        part.Properties ??= new Ap.Properties();
        var props = part.Properties;

        // Schema order: Manager before Company, both before the statistical/application elements.
        if (manager is not null)
        {
            SetAppValue<Ap.Manager>(props, manager,
                typeof(Ap.Company), typeof(Ap.Pages), typeof(Ap.Words), typeof(Ap.Characters),
                typeof(Ap.PresentationFormat), typeof(Ap.Lines), typeof(Ap.Paragraphs), typeof(Ap.Slides),
                typeof(Ap.Notes), typeof(Ap.TotalTime), typeof(Ap.HiddenSlides), typeof(Ap.MultimediaClips),
                typeof(Ap.ScaleCrop), typeof(Ap.HeadingPairs), typeof(Ap.TitlesOfParts), typeof(Ap.LinksUpToDate),
                typeof(Ap.CharactersWithSpaces), typeof(Ap.SharedDocument), typeof(Ap.HyperlinkBase), typeof(Ap.HyperlinkList),
                typeof(Ap.HyperlinksChanged), typeof(Ap.DigitalSignature), typeof(Ap.Application), typeof(Ap.ApplicationVersion),
                typeof(Ap.DocumentSecurity));
        }

        if (company is not null)
        {
            SetAppValue<Ap.Company>(props, company,
                typeof(Ap.Pages), typeof(Ap.Words), typeof(Ap.Characters), typeof(Ap.PresentationFormat),
                typeof(Ap.Lines), typeof(Ap.Paragraphs), typeof(Ap.Slides), typeof(Ap.Notes), typeof(Ap.TotalTime),
                typeof(Ap.HiddenSlides), typeof(Ap.MultimediaClips), typeof(Ap.ScaleCrop), typeof(Ap.HeadingPairs),
                typeof(Ap.TitlesOfParts), typeof(Ap.LinksUpToDate), typeof(Ap.CharactersWithSpaces),
                typeof(Ap.SharedDocument), typeof(Ap.HyperlinkBase), typeof(Ap.HyperlinkList), typeof(Ap.HyperlinksChanged),
                typeof(Ap.DigitalSignature), typeof(Ap.Application), typeof(Ap.ApplicationVersion), typeof(Ap.DocumentSecurity));
        }
    }

    private static void SetAppValue<T>(Ap.Properties props, string value, params Type[] successors)
        where T : OpenXmlLeafTextElement, new()
    {
        var existing = props.GetFirstChild<T>();
        var normalized = DocumentPropertyValues.NormalizeString(value);
        if (normalized is null)
        {
            existing?.Remove();
            return;
        }

        if (existing is not null)
        {
            existing.Text = normalized;
            return;
        }

        var element = new T { Text = normalized };
        var anchor = FirstChildAfter(props, successors);
        if (anchor is null)
        {
            props.AppendChild(element);
        }
        else
        {
            props.InsertBefore(element, anchor);
        }
    }

    private static OpenXmlElement? FirstChildAfter(OpenXmlElement parent, params Type[] types) =>
        parent.ChildElements.FirstOrDefault(c => types.Contains(c.GetType()));

    private static void SetCustomProperties(WordprocessingDocument doc, IReadOnlyDictionary<string, JsonElement> custom)
    {
        var part = doc.CustomFilePropertiesPart;
        foreach (var (name, jsonValue) in custom)
        {
            var value = DocumentPropertyValues.FromJson(name, jsonValue);
            part ??= doc.AddCustomFilePropertiesPart();
            part.Properties ??= new Cp.Properties();
            var props = part.Properties;

            var existing = props.Elements<Cp.CustomDocumentProperty>()
                .FirstOrDefault(p => string.Equals(p.Name?.Value, name, StringComparison.Ordinal));

            if (value is null)
            {
                existing?.Remove();
                continue;
            }

            if (existing is not null)
            {
                existing.RemoveAllChildren();
                existing.AppendChild(BuildCustomValue(value));
            }
            else
            {
                var nextId = props.Elements<Cp.CustomDocumentProperty>()
                    .Select(p => p.PropertyId?.Value ?? 1).DefaultIfEmpty(1).Max() + 1;
                props.AppendChild(new Cp.CustomDocumentProperty(BuildCustomValue(value))
                {
                    FormatId = CustomPropertyFormatId,
                    PropertyId = nextId,
                    Name = name,
                });
            }
        }

        if (part is not null && !(part.Properties?.Elements<Cp.CustomDocumentProperty>().Any() ?? false))
        {
            doc.DeletePart(part);
        }
    }

    private static OpenXmlElement BuildCustomValue(object value) => value switch
    {
        string s => new Vt.VTLPWSTR { Text = s },
        bool b => new Vt.VTBool { Text = b ? "true" : "false" },
        int i => new Vt.VTInt32 { Text = i.ToString(CultureInfo.InvariantCulture) },
        double d => new Vt.VTDouble { Text = d.ToString("R", CultureInfo.InvariantCulture) },
        _ => throw OfficeMcpException.InvalidData("неподдерживаемый тип свойства"),
    };

    private static object? ReadCustomValue(Cp.CustomDocumentProperty property) => property.FirstChild switch
    {
        Vt.VTLPWSTR s => DocumentPropertyValues.NormalizeString(s.Text),
        Vt.VTLPSTR s => DocumentPropertyValues.NormalizeString(s.Text),
        Vt.VTBString s => DocumentPropertyValues.NormalizeString(s.Text),
        Vt.VTBool b => b.Text is "true" or "1",
        Vt.VTFileTime f => ReadDateText(f.Text),
        Vt.VTDate v => ReadDateText(v.Text),
        Vt.VTInt32 i => ReadNumberText(i.Text),
        Vt.VTInteger i => ReadNumberText(i.Text),
        Vt.VTDouble r => ReadNumberText(r.Text),
        Vt.VTFloat r => ReadNumberText(r.Text),
        _ => DocumentPropertyValues.NormalizeString(property.InnerText),
    };

    private static object? ReadDateText(string? text) =>
        DocumentPropertyValues.ParseIso(text) is { } date ? DocumentPropertyValues.ToIso(date) : text;

    private static object? ReadNumberText(string? text)
    {
        if (int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var i))
        {
            return i;
        }

        return double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var d) ? d : text;
    }
}
