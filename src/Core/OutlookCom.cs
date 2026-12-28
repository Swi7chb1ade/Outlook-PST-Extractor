using System.Diagnostics;
using System.Reflection;
using System.Runtime.InteropServices;

namespace PstExtractor.Core;

/// <summary>
/// Late-bound calls to Outlook. Outlook rejects calls while it is busy, for example when it
/// has a dialog open, so those calls are retried instead of being treated as failures.
/// </summary>
internal sealed class OutlookCom(TimeSpan busyTimeout, CancellationToken cancellationToken)
{
    private static readonly TimeSpan RetryDelay = TimeSpan.FromMilliseconds(250);

    public object? Get(object target, string property, params object[] arguments) =>
        Invoke(target, property, BindingFlags.GetProperty, arguments);

    public int GetInt(object target, string property) => Convert.ToInt32(Get(target, property));

    public object? Call(object target, string method, params object[] arguments) =>
        Invoke(target, method, BindingFlags.InvokeMethod, arguments);

    private object? Invoke(object target, string member, BindingFlags kind, object[] arguments)
    {
        var started = Stopwatch.GetTimestamp();
        while (true)
        {
            try
            {
                return target.GetType().InvokeMember(member, kind, null, target, arguments);
            }
            catch (Exception ex) when (IsBusy(ex))
            {
                if (Stopwatch.GetElapsedTime(started) >= busyTimeout)
                {
                    throw new OutlookBusyException();
                }
            }

            cancellationToken.WaitHandle.WaitOne(RetryDelay);
            cancellationToken.ThrowIfCancellationRequested();
        }
    }

    private static bool IsBusy(Exception ex) =>
        ex.GetBaseException().HResult is
            unchecked((int)0x80010001) or // Call was rejected by callee
            unchecked((int)0x8001010A);   // Server is busy, retry later

    // Once Outlook has closed, crashed or stopped responding, every further call would fail too.
    public static bool IsUnavailable(Exception ex) =>
        ex.GetBaseException() is OutlookBusyException ||
        ex.GetBaseException().HResult is
            unchecked((int)0x800706BA) or // RPC server unavailable
            unchecked((int)0x800706BE) or // RPC call failed
            unchecked((int)0x800706BF) or // RPC call failed and did not run
            unchecked((int)0x80010007) or // Server died
            unchecked((int)0x80010108);   // Object disconnected from its clients

    public static void Release(object? value)
    {
        if (value is not null && Marshal.IsComObject(value))
        {
            Marshal.FinalReleaseComObject(value);
        }
    }

    private sealed class OutlookBusyException()
        : Exception("Outlook is busy and stopped responding. Close any open Outlook dialogs, then try again.");
}
