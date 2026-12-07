using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;

namespace OfficeDotNetMCP.Infrastructure.Office;

/// <summary>
/// Access to the COM Running Object Table. Replaces Marshal.GetActiveObject,
/// which is not available on modern .NET.
/// </summary>
internal static class RunningObjectTable
{
    [DllImport("ole32.dll")]
    private static extern int GetRunningObjectTable(int reserved, out IRunningObjectTable rot);

    [DllImport("ole32.dll")]
    private static extern int CreateBindCtx(int reserved, out IBindCtx bindCtx);

    public static bool TryGetObject(Func<string, bool> monikerMatcher, out object comObject)
    {
        comObject = null!;
        if (GetRunningObjectTable(0, out var rot) != 0)
        {
            return false;
        }

        IBindCtx? bindCtx = null;
        IEnumMoniker? enumMoniker = null;
        try
        {
            if (CreateBindCtx(0, out bindCtx) != 0)
            {
                return false;
            }

            rot.EnumRunning(out enumMoniker);
            var monikers = new IMoniker[1];
            while (enumMoniker.Next(1, monikers, IntPtr.Zero) == 0)
            {
                string displayName;
                try
                {
                    monikers[0].GetDisplayName(bindCtx, null!, out displayName);
                }
                catch (COMException)
                {
                    continue;
                }

                if (!monikerMatcher(displayName))
                {
                    continue;
                }

                try
                {
                    rot.GetObject(monikers[0], out var obj);
                    if (obj is not null)
                    {
                        comObject = obj;
                        return true;
                    }
                }
                catch (COMException)
                {
                    // Entry disappeared or is not accessible - keep scanning.
                }
            }

            return false;
        }
        finally
        {
            if (enumMoniker is not null) Marshal.ReleaseComObject(enumMoniker);
            if (bindCtx is not null) Marshal.ReleaseComObject(bindCtx);
            Marshal.ReleaseComObject(rot);
        }
    }
}
