using System.Diagnostics;
using System.Runtime.InteropServices;
using Microsoft.Extensions.Logging;

namespace OfficeDotNetMCP.Infrastructure.Office;

/// <summary>Outcome of probing a running Office instance: a busy one is alive, not gone.</summary>
internal enum AppLiveness
{
    Alive,
    Busy,
    Dead,
}

/// <summary>
/// Helpers for the quit-on-last-close lifecycle. Excel keeps running after Quit while any
/// external client holds a ROT reference, and a quitting instance stays in the ROT until its
/// process dies — so the manager waits for the exit before returning from close. The liveness
/// check recovers a cached reference when the application exited anyway (Word quits even with
/// references held, and the user can close their own instance at any time).
/// </summary>
internal static class OfficeAppHealth
{
    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);

    /// <summary>True when the exception means the COM server is gone (not merely busy).</summary>
    public static bool IsDeadConnection(Exception ex) =>
        ex is InvalidComObjectException ||
        (ex is COMException com && com.HResult is
            unchecked((int)0x80010108) or // RPC_E_DISCONNECTED
            unchecked((int)0x800401FD) or // CO_E_OBJNOTCONNECTED
            unchecked((int)0x80010006) or // RPC_E_CONNECTION_TERMINATED
            unchecked((int)0x80010007) or // RPC_E_SERVER_DIED
            unchecked((int)0x80010008) or // RPC_E_SERVER_DIED_DNE
            unchecked((int)0x800706BA) or // RPC_S_SERVER_UNAVAILABLE
            unchecked((int)0x800706BE));  // RPC_S_CALL_FAILED

    /// <summary>True when the COM server is alive but refused the call because it is busy
    /// (typically a modal dialog): the caller must not treat the instance as dead.</summary>
    public static bool IsBusyConnection(Exception ex) =>
        ex is COMException com && com.HResult is
            unchecked((int)0x80010001) or // RPC_E_CALL_REJECTED
            unchecked((int)0x8001010A);   // RPC_E_SERVERCALL_RETRYLATER

    /// <summary>Resolves the owning process id while the window is still alive (before Quit).</summary>
    public static int TryGetProcessId(int hwnd) =>
        hwnd != 0 && GetWindowThreadProcessId((IntPtr)hwnd, out var pid) != 0 ? (int)pid : 0;

    /// <summary>Snapshot of the process ids currently running under the given name.</summary>
    public static HashSet<int> SnapshotProcessIds(string processName)
    {
        var ids = new HashSet<int>();
        foreach (var p in Process.GetProcessesByName(processName))
        {
            ids.Add(p.Id);
            p.Dispose();
        }

        return ids;
    }

    /// <summary>The id of the single process that appeared since the snapshot (0 when none/ambiguous).</summary>
    public static int FindNewProcessId(string processName, HashSet<int> snapshot)
    {
        var found = 0;
        foreach (var p in Process.GetProcessesByName(processName))
        {
            using (p)
            {
                if (!snapshot.Contains(p.Id))
                {
                    if (found != 0)
                    {
                        return 0;
                    }

                    found = p.Id;
                }
            }
        }

        return found;
    }

    /// <summary>Waits (bounded) for the process to exit after Quit; never throws.</summary>
    public static void WaitForExit(int pid, ILogger logger)
    {
        if (pid == 0)
        {
            return;
        }

        try
        {
            using var process = Process.GetProcessById(pid);
            if (!process.WaitForExit(15_000))
            {
                logger.LogWarning("Office process {Pid} did not exit within 15s after Quit.", pid);
            }
        }
        catch (ArgumentException)
        {
            // Already exited.
        }
    }
}
