using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Runtime.Versioning;

namespace ExcelLive;

// Excel queries the sink for the outgoing dispatch IID before advising it.
[ComVisible(true), Guid("00024413-0000-0000-c000-000000000046")]
[InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
public interface IExcelAppEventsSink
{
    [DispId(1558)] void SheetSelectionChange([MarshalAs(UnmanagedType.IDispatch)] object sheet,
        [MarshalAs(UnmanagedType.IDispatch)] object target);
    [DispId(1556)] void WindowActivate([MarshalAs(UnmanagedType.IDispatch)] object workbook,
        [MarshalAs(UnmanagedType.IDispatch)] object window);
    [DispId(1561)] void SheetActivate([MarshalAs(UnmanagedType.IDispatch)] object sheet);
}

[ComVisible(true), ClassInterface(ClassInterfaceType.None), ComDefaultInterface(typeof(IExcelAppEventsSink))]
public sealed class ExcelAppEventsSink(Action changed) : IExcelAppEventsSink
{
    void IExcelAppEventsSink.SheetSelectionChange(object sheet, object target) => changed();
    void IExcelAppEventsSink.WindowActivate(object workbook, object window) => changed();
    void IExcelAppEventsSink.SheetActivate(object sheet) => changed();
}

[ComVisible(true), Guid("0002440f-0000-0000-c000-000000000046")]
[InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
public interface IExcelChartEventsSink
{
    [DispId(235)] void Select(int element, int series, int point);
}

[ComVisible(true), ClassInterface(ClassInterfaceType.None), ComDefaultInterface(typeof(IExcelChartEventsSink))]
public sealed class ExcelChartEventsSink(Action<int,int,int> selected) : IExcelChartEventsSink
{
    void IExcelChartEventsSink.Select(int element, int series, int point) => selected(element, series, point);
}

internal sealed class ExcelCleanupException(string message, Exception? inner = null) : Exception(message, inner);

internal sealed class ExcelEventConnection(IConnectionPoint point, int cookie, Action release, Action wait) : IDisposable
{
    bool disposed;

    [SupportedOSPlatform("windows")]
    internal static ExcelEventConnection Connect(object source, Type events, object sink)
    {
        Guid iid = events.GUID;
        ((IConnectionPointContainer)source).FindConnectionPoint(ref iid, out var point);
        if (point == null) throw new InvalidOperationException("Excel event connection point is unavailable.");
        try
        {
            point.Advise(sink, out int cookie);
            return new(point, cookie, () => ComScope.Release(point), SelectionWatcher.WaitForMessages);
        }
        catch
        {
            ComScope.Release(point);
            throw;
        }
    }

    public void Dispose()
    {
        if (disposed) return;
        disposed = true;
        try
        {
            // ComEventsHelper.Remove hides Unadvise errors. Keep the cookie and
            // connection point until a rejected call can be retried on this STA.
            for (int attempt = 0; ; attempt++)
            {
                try { point.Unadvise(cookie); break; }
                catch (COMException e) when (e.HResult == unchecked((int)0x80040200))
                { break; } // CONNECT_E_NOCONNECTION: the cookie is already inactive
                catch (COMException e) when (attempt < 9 && ReferenceState.Error(e).State == "busy") { wait(); }
                catch (Exception e) { throw new ExcelCleanupException($"Excel Unadvise failed (0x{e.HResult:X8}).", e); }
            }
        }
        finally { release(); }
    }
}
