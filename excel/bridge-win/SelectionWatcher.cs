using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Text.Json;

namespace ExcelLive;

[SupportedOSPlatform("windows")]
internal static class SelectionWatcher
{
    [StructLayout(LayoutKind.Sequential)]
    struct MSG
    {
        public nint hwnd;
        public uint message;
        public nuint wParam;
        public nint lParam;
        public uint time;
        public int x, y;
        public uint lPrivate;
    }
    [DllImport("user32.dll", EntryPoint="PeekMessageW")] static extern bool PeekMessage(out MSG msg, nint hwnd, uint min, uint max, uint remove);
    [DllImport("user32.dll")] static extern bool TranslateMessage(ref MSG msg);
    [DllImport("user32.dll", EntryPoint="DispatchMessageW")] static extern nint DispatchMessage(ref MSG msg);
    [DllImport("user32.dll")] static extern uint MsgWaitForMultipleObjectsEx(uint count, nint handles, uint timeout, uint mask, uint flags);

    static readonly Guid Events = new("00024413-0000-0000-c000-000000000046"); // Excel.AppEvents

    // Only mark dirty during an Excel callback. Re-entering a busy COM server
    // to read a range inside the callback can stall the Excel UI.
    sealed class Subscription : IDisposable
    {
        readonly object application,frame,workbook;
        readonly List<(int id, Delegate callback)> handlers = new();
        public long Due { get; set; }
        static readonly Guid ChartEvents = new("0002440f-0000-0000-c000-000000000046");
        ComScope? chartLease;
        Com? activeChart;
        string? focus;
        readonly Action<int,int,int> onElement;
        public ChartHit? Hit { get; private set; }
        public Subscription(Com app)
        {
            application = app.Raw;
            frame = app.Frame.Raw;
            workbook = app.Book.Raw;
            onElement = (element,series,point) => { Hit=ChartHit.Decode(element,series,point); Dirty(); };
            try
            {
                Listen(1558, (Action<object,object>)Changed); // SheetSelectionChange
                Listen(1556, (Action<object,object>)Changed); // WindowActivate
                Listen(1561, (Action<object>)Activated);      // SheetActivate
                Dirty();
            }
            catch { Dispose(); throw; }
        }
        void Listen(int id, Delegate handler)
        {
            ComEventsHelper.Combine(application, Events, id, handler);
            handlers.Add((id, handler));
        }
        void Changed(object first, object second)
        {
            Dirty();
            ComScope.Release(second);
            ComScope.Release(first);
        }
        void Activated(object sheet)
        {
            Dirty();
            ComScope.Release(sheet);
        }
        void Dirty() => Due = Environment.TickCount64 + 100;
        // The lease for an event source must survive the sampling batch, and
        // must be released on this same STA when the user leaves the chart.
        public void CheckFocus()
        {
            ComScope? fresh = new();
            try
            {
                string next = ExcelComClient.FocusKey(new Com(fresh,frame),workbook,out var chart);
                if (next==focus && ReferenceEquals(activeChart?.Raw,chart?.Raw)) return;
                DetachChart();
                focus=next;
                if (chart!=null)
                {
                    activeChart=chart; chartLease=fresh; fresh=null;
                    try { ComEventsHelper.Combine(chart.Raw,ChartEvents,235,onElement); }
                    catch(Exception e) { Console.Error.WriteLine("Chart.Select: "+e.Message); }
                }
                // Focus changes via polling are already sampled after the click.
                if (Due==0) Due=Environment.TickCount64;
            }
            finally { fresh?.Dispose(); }
        }
        void DetachChart()
        {
            if(activeChart!=null)
                try { ComEventsHelper.Remove(activeChart.Raw,ChartEvents,235,onElement); }
                catch(Exception e) { Console.Error.WriteLine("Chart unhook: "+e.Message); }
            Hit=null; activeChart=null; chartLease?.Dispose(); chartLease=null;
        }
        public void Dispose()
        {
            DetachChart();
            foreach (var h in handlers)
                try { ComEventsHelper.Remove(application, Events, h.id, h.callback); }
                catch (Exception e) { Console.Error.WriteLine($"Unsubscribe: {e.Message}"); }
            handlers.Clear();
        }
    }

    internal static bool Pump()
    {
        while (PeekMessage(out var msg,0,0,0,1))
        {
            if (msg.message==0x12) return false;
            TranslateMessage(ref msg);
            DispatchMessage(ref msg);
        }
        return true;
    }

    public static void Run(CancellationToken stop)
    {
        string? last = null;
        nint root = 0;
        void Notify(object payload)
        {
            string line = JsonSerializer.Serialize(payload, Program.Json);
            if (last == line) return;
            Console.WriteLine(line);
            Console.Out.Flush();
            last = line;
        }

        while (!stop.IsCancellationRequested)
        {
            try
            {
                root = ExcelWindow.Target();
                using var scope = new ComScope();
                var app = ExcelWindow.Attach(scope, root);
                using var subscription = new Subscription(app);
                // A different XLMAIN can have the same sheet, address and preview.
                // Always send the first sample on a new connection.
                last = null;
                long nextTarget = 0, nextFocus = 0, nextRefresh = Environment.TickCount64 + 2500;
                while (!stop.IsCancellationRequested)
                {
                    if (!Pump()) return;
                    long now = Environment.TickCount64;
                    if (now >= nextTarget)
                    {
                        nextTarget = now + 150;
                        if (ExcelWindow.Target() != root) break;
                    }
                    if (now>=nextFocus || subscription.Due>0 && now>=subscription.Due)
                    {
                        WorkbookAnchor.Verify(app,root);
                        subscription.CheckFocus();
                        nextFocus=now+320;
                    }
                    // Heartbeat recovers missed events (EnableEvents=False), stale previews and COM disconnects.
                    if (subscription.Due > 0 ? now >= subscription.Due : now >= nextRefresh)
                    {
                        subscription.Due = 0;
                        nextRefresh = now + 2500;
                        using var batch = scope.Batch();
                        var snapshot = ExcelComClient.Selection(app, root, subscription.Hit);
                        if (subscription.Due == 0) Notify(snapshot);
                    }
                    MsgWaitForMultipleObjectsEx(0, 0, 16, 0x04FF, 4);
                }
            }
            catch (Exception e)
            {
                var state=ReferenceState.Error(e);
                Notify(new { @event = "selection_unavailable", message = state.State=="busy" ?
                    "Excel 正在编辑或忙碌，结束后将自动恢复。已保留引用和草稿。" : e.Message });
                stop.WaitHandle.WaitOne(650);
            }
        }
    }
}
