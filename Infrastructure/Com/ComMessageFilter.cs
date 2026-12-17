using System.Runtime.InteropServices;

namespace OfficeDotNetMCP.Infrastructure.Com;

/// <summary>
/// OLE message filter interface. Registering an implementation on the dispatcher's STA thread
/// bounds how long a rejected outgoing COM call is retried: without it a call to an Office
/// instance that is alive but not pumping messages (a modal dialog left open by the user) never
/// returns, and the single dispatcher queue every live tool depends on stays blocked.
/// </summary>
[ComImport]
[Guid("00000016-0000-0000-C000-000000000046")]
[InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
internal interface IOleMessageFilter
{
    [PreserveSig]
    int HandleInComingCall(int dwCallType, IntPtr hTaskCaller, int dwTickCount, IntPtr lpInterfaceInfo);

    [PreserveSig]
    int RetryRejectedCall(IntPtr hTaskCallee, int dwTickCount, int dwRejectType);

    [PreserveSig]
    int MessagePending(IntPtr hTaskCallee, int dwTickCount, int dwPendingType);
}

internal sealed class ComMessageFilter : IOleMessageFilter
{
    /// <summary>How many times a rejected call is retried before it is cancelled.</summary>
    public const int RetryLimit = 5;

    /// <summary>Base back-off step; the n-th retry waits n times this long.</summary>
    public const int RetryDelayMs = 200;

    private const int ServerCallIsHandled = 0;
    private const int ServerCallRetryLater = 2;
    private const int PendingMsgWaitDefProcess = 2;
    private const int CancelCall = -1;

    private int _retries;
    private int _lastTickCount;

    public int HandleInComingCall(int dwCallType, IntPtr hTaskCaller, int dwTickCount, IntPtr lpInterfaceInfo) =>
        ServerCallIsHandled;

    public int RetryRejectedCall(IntPtr hTaskCallee, int dwTickCount, int dwRejectType)
    {
        if (dwRejectType != ServerCallRetryLater)
        {
            return CancelCall;
        }

        // dwTickCount is how long the current call has been pending, so a smaller value than the
        // previous rejection means a new call started: the budget belongs to the call, not to the
        // filter, otherwise one busy episode would exhaust retries for the whole server lifetime.
        if (dwTickCount < _lastTickCount)
        {
            _retries = 0;
        }

        _lastTickCount = dwTickCount;
        if (_retries >= RetryLimit)
        {
            return CancelCall;
        }

        _retries++;
        return RetryDelayMs * _retries;
    }

    public int MessagePending(IntPtr hTaskCallee, int dwTickCount, int dwPendingType) =>
        PendingMsgWaitDefProcess;
}

/// <summary>Registration is per-thread: only the STA thread that makes the COM calls may install it.</summary>
internal static class ComMessageFilterRegistration
{
    [DllImport("ole32.dll")]
    private static extern int CoRegisterMessageFilter(IOleMessageFilter? newFilter, out IOleMessageFilter? previous);

    public static IOleMessageFilter? Register(ComMessageFilter filter)
    {
        CoRegisterMessageFilter(filter, out var previous);
        return previous;
    }

    public static void Restore(IOleMessageFilter? previous) => CoRegisterMessageFilter(previous, out _);
}
