using System.Runtime.InteropServices;

namespace MSMCP;

/// <summary>
/// Attaches to an already-running Office application; never launches Office.
/// Edits are implemented separately with explicit local confirmation.
/// </summary>
internal static class OfficeCom
{
    // A timed-out Office COM request may continue running on its STA thread.
    // Keep this gate held until that thread actually exits to avoid an
    // unbounded pile-up of calls into an unresponsive Office instance.
    private static readonly SemaphoreSlim Gate = new(1, 1);

    [DllImport("ole32.dll", CharSet = CharSet.Unicode, PreserveSig = true)]
    private static extern int CLSIDFromProgID(
        [MarshalAs(UnmanagedType.LPWStr)] string progId, out Guid classId);

    [DllImport("oleaut32.dll", PreserveSig = true)]
    private static extern int GetActiveObject(
        ref Guid classId, IntPtr reserved,
        [MarshalAs(UnmanagedType.IUnknown)] out object? instance);

    public static string RunInSta(Func<string> operation) =>
        RunInSta(_ => operation(), TimeSpan.FromSeconds(15));

    /// <summary>
    /// Cancellation is cooperative. If a confirmation dialog remains open
    /// after the deadline, the worker must observe this cancellation before
    /// performing an Office edit. A COM call already in progress is not abortable.
    /// </summary>
    public static string RunInSta(Func<CancellationToken, string> operation, TimeSpan timeout)
    {
        if (!OperatingSystem.IsWindows())
            throw new PlatformNotSupportedException("MSMCP desktop transport requires Windows.");

        if (!Gate.Wait(TimeSpan.FromSeconds(2)))
            throw new TimeoutException("An Office request is still in progress.");

        string? value = null;
        Exception? fault = null;
        var cts = new CancellationTokenSource();
        var worker = new Thread(() =>
        {
            try { value = operation(cts.Token); }
            catch (Exception ex) { fault = ex; }
            finally { cts.Dispose(); Gate.Release(); }
        }) { IsBackground = true, Name = "MSMCP-Office-STA" };

        try
        {
            worker.SetApartmentState(ApartmentState.STA);
            worker.Start();
        }
        catch
        {
            cts.Dispose();
            Gate.Release();
            throw;
        }

        if (!worker.Join(timeout))
        {
            try { cts.Cancel(); } catch (ObjectDisposedException) { /* completed at deadline */ }
            throw new TimeoutException("Office request timed out. A blocked COM operation may still be running.");
        }

        if (fault is not null) throw fault;
        return value ?? "";
    }

    public static object? Attach(string progId)
    {
        // Do not fall back to Activator.CreateInstance: it could launch Office.
        int result = CLSIDFromProgID(progId, out Guid clsid);
        if (result < 0) return null; // Office not registered on this machine.

        try
        {
            result = GetActiveObject(ref clsid, IntPtr.Zero, out object? instance);
            return result < 0 ? null : instance;
        }
        catch (COMException)
        {
            return null; // No accessible instance in this session's ROT.
        }
    }

    public static void Release(object? instance)
    {
        if (instance is not null && Marshal.IsComObject(instance))
            Marshal.ReleaseComObject(instance);
    }
}
