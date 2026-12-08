using System.Runtime.InteropServices;
using System.Text.Json;
using OfficeDotNetMCP.Infrastructure.Com;
using OfficeDotNetMCP.Infrastructure.Office;
using ExcelWorkbook = Microsoft.Office.Interop.Excel.Workbook;

namespace OfficeDotNetMCP.Infrastructure.Excel;

/// <summary>
/// Live-mode workbook metadata (stage 3.6) via BuiltinDocumentProperties/CustomDocumentProperties.
/// The collections are dispatch-only (casting to Microsoft.Office.Core.DocumentProperties fails
/// with E_NOINTERFACE), so all access uses dynamic/IDispatch. Built-in properties are addressed
/// by locale-independent index; reading an unset date/statistic property throws and maps to null.
/// </summary>
public sealed partial class ExcelLiveService
{
    // Index map verified on Excel 16 (ru-RU); names are localized, indices are not.
    private const int PropTitle = 1;
    private const int PropSubject = 2;
    private const int PropAuthor = 3;
    private const int PropKeywords = 4;
    private const int PropComments = 5;
    private const int PropLastAuthor = 7;
    private const int PropCreated = 11;
    private const int PropModified = 12;
    private const int PropCategory = 18;
    private const int PropManager = 20;
    private const int PropCompany = 21;

    public Task<WorkbookProperties> GetPropertiesAsync(string workbook, CancellationToken cancellationToken = default) =>
        com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            try
            {
                return ReadLiveProperties(wb);
            }
            finally
            {
                ComRelease.Release(wb);
            }
        }, cancellationToken);

    public Task<WorkbookProperties> SetPropertiesAsync(string workbook, PropertiesSpec spec, CancellationToken cancellationToken = default)
    {
        if (spec.Custom is not null)
        {
            foreach (var name in spec.Custom.Keys)
            {
                DocumentPropertyValues.ValidateName(name);
            }
        }

        return com.InvokeAsync(() =>
        {
            var wb = AcquireWorkbook(workbook);
            try
            {
                dynamic builtin = wb.BuiltinDocumentProperties;
                try
                {
                    SetBuiltin(builtin, PropTitle, spec.Title);
                    SetBuiltin(builtin, PropSubject, spec.Subject);
                    SetBuiltin(builtin, PropAuthor, spec.Author);
                    SetBuiltin(builtin, PropKeywords, spec.Keywords);
                    SetBuiltin(builtin, PropComments, spec.Description);
                    SetBuiltin(builtin, PropCategory, spec.Category);
                    SetBuiltin(builtin, PropManager, spec.Manager);
                    SetBuiltin(builtin, PropCompany, spec.Company);
                }
                finally
                {
                    Marshal.ReleaseComObject((object)builtin);
                }

                if (spec.Custom is { Count: > 0 })
                {
                    dynamic custom = wb.CustomDocumentProperties;
                    try
                    {
                        foreach (var (name, value) in spec.Custom)
                        {
                            SetLiveCustom(custom, name, value);
                        }
                    }
                    finally
                    {
                        Marshal.ReleaseComObject((object)custom);
                    }
                }

                return ReadLiveProperties(wb);
            }
            finally
            {
                ComRelease.Release(wb);
            }
        }, cancellationToken);
    }

    private static WorkbookProperties ReadLiveProperties(ExcelWorkbook wb)
    {
        string? title, subject, author, keywords, description, category, manager, company, lastModifiedBy, created, modified;
        dynamic builtin = wb.BuiltinDocumentProperties;
        try
        {
            title = ReadBuiltinString(builtin, PropTitle);
            subject = ReadBuiltinString(builtin, PropSubject);
            author = ReadBuiltinString(builtin, PropAuthor);
            keywords = ReadBuiltinString(builtin, PropKeywords);
            description = ReadBuiltinString(builtin, PropComments);
            category = ReadBuiltinString(builtin, PropCategory);
            manager = ReadBuiltinString(builtin, PropManager);
            company = ReadBuiltinString(builtin, PropCompany);
            lastModifiedBy = ReadBuiltinString(builtin, PropLastAuthor);
            created = ReadBuiltinDate(builtin, PropCreated);
            modified = ReadBuiltinDate(builtin, PropModified);
        }
        finally
        {
            Marshal.ReleaseComObject((object)builtin);
        }

        var custom = new Dictionary<string, object?>();
        dynamic cd = wb.CustomDocumentProperties;
        try
        {
            int count = cd.Count;
            for (var i = 1; i <= count; i++)
            {
                dynamic property = cd[i];
                try
                {
                    custom[(string)property.Name] = DocumentPropertyValues.NormalizeRead((object?)property.Value);
                }
                finally
                {
                    Marshal.ReleaseComObject((object)property);
                }
            }
        }
        finally
        {
            Marshal.ReleaseComObject((object)cd);
        }

        return new WorkbookProperties(title, subject, author, keywords, description, category,
            company, manager, lastModifiedBy, created, modified, custom);
    }

    private static string? ReadBuiltinString(dynamic props, int index)
    {
        dynamic property = props[index];
        try
        {
            return DocumentPropertyValues.NormalizeString(property.Value as string);
        }
        catch (COMException)
        {
            return null;
        }
        finally
        {
            Marshal.ReleaseComObject((object)property);
        }
    }

    private static string? ReadBuiltinDate(dynamic props, int index)
    {
        dynamic property = props[index];
        try
        {
            return property.Value is DateTime date ? DocumentPropertyValues.ToIso(date) : null;
        }
        catch (COMException)
        {
            return null;
        }
        finally
        {
            Marshal.ReleaseComObject((object)property);
        }
    }

    private static void SetBuiltin(dynamic props, int index, string? value)
    {
        if (value is null)
        {
            return;
        }

        dynamic property = props[index];
        try
        {
            property.Value = value;
        }
        finally
        {
            Marshal.ReleaseComObject((object)property);
        }
    }

    private static void SetLiveCustom(dynamic cd, string name, JsonElement jsonValue)
    {
        var value = DocumentPropertyValues.FromJson(name, jsonValue);

        dynamic? existing = null;
        try
        {
            existing = cd[name];
        }
        catch (ArgumentException)
        {
            // Missing custom property: Item throws instead of returning null.
        }

        if (existing is not null)
        {
            try
            {
                // Assigning a value of a different type throws DISP_E_TYPEMISMATCH,
                // so updates always go through delete + re-add.
                existing.Delete();
            }
            finally
            {
                Marshal.ReleaseComObject((object)existing);
            }
        }

        if (value is not null)
        {
            var typeCode = value switch
            {
                string => 4,   // msoPropertyTypeString
                bool => 2,     // msoPropertyTypeBoolean
                int => 1,      // msoPropertyTypeNumber
                double => 5,   // msoPropertyTypeFloat
                _ => throw OfficeMcpException.InvalidData("неподдерживаемый тип свойства"),
            };
            cd.Add(name, false, typeCode, value);
        }
    }
}
