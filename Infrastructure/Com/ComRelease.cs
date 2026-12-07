using System.Runtime.InteropServices;

namespace OfficeDotNetMCP.Infrastructure.Com;

/// <summary>
/// Safe release of RCWs. Must be called on the COM dispatcher thread for objects
/// created there; never throws so it can be used in finally blocks.
/// </summary>
public static class ComRelease
{
    public static void Release(params object?[] comObjects)
    {
        foreach (var obj in comObjects)
        {
            if (obj is null || !Marshal.IsComObject(obj))
            {
                continue;
            }

            try
            {
                Marshal.ReleaseComObject(obj);
            }
            catch (InvalidComObjectException)
            {
                // Already released - nothing to do.
            }
        }
    }
}
