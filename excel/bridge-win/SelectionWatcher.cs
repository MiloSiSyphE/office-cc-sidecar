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

    sealed class Subscription : IDisposable
    {
        readonly Com app;
        readonly List<(int id, Delegate callback)> handlers = new();
        public SelectionWatchTiming Timing { get; } = new(Environment.TickCount64);
        static readonly Guid ChartEvents = new("0002440f-0000-0000-c000-000000000046");
        ComScope? observedLease, chartLease;
        Com? observedChart, activeChart;
        string? focus;
        Action<int,int,int>? onElement;
        public ChartHit? Hit { get; private set; }
        public object? HitChart => activeChart?.Raw;

        public Subscription(Com app)
        {
            this.app = app;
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
            ComEventsHelper.Combine(app.Raw, Events, id, handler);
            handlers.Add((id, handler));
        }

        // Event arguments are borrowed from the COM sink. Releasing a shared
        // RCW here can enter Excel mid-callback or invalidate a live lease.
        void Changed(object _, object __) => Dirty();
        void Activated(object _) => Dirty();
        void Dirty() => Timing.Changed(Environment.TickCount64);

        public void CheckFocus(long revision)
        {
            ComScope? fresh = new();
            try
            {
                string? next = ExcelComClient.FocusKey(new Com(fresh, app.Frame.Raw), app.Book.Raw, out var chart);
                if (revision != Timing.Revision) return;
                if (next == null || next != focus || !ReferenceEquals(observedChart?.Raw, chart?.Raw))
                {
                    observedLease?.Dispose();
                    observedLease = chart == null ? null : fresh;
                    if (observedLease != null) fresh = null;
                    observedChart = chart;
                    focus = next;
                    Dirty();
                    return;
                }
                if (ReferenceEquals(activeChart?.Raw, chart?.Raw)) return;

                // Wait for the same chart on two quiet, ready probes before
                // walking its parent chain or changing the connection point.
                if (chart != null) WorkbookAnchor.RequireOwner(chart, app.Book.Raw);
                if (revision != Timing.Revision) return;
                DetachChart();
                if (chart == null || revision != Timing.Revision) return;
                activeChart = chart;
                chartLease = fresh;
                fresh = null;
                onElement = (element, series, point) =>
                {
                    if (!ReferenceEquals(activeChart, chart)) return;
                    Hit = ChartHit.Decode(element, series, point);
                    Dirty();
                };
                try { ComEventsHelper.Combine(chart.Raw, ChartEvents, 235, onElement); }
                catch (Exception e) { Console.Error.WriteLine("Chart.Select: " + e.Message); }
            }
            finally { fresh?.Dispose(); }
        }

        void DetachChart()
        {
            var chart = activeChart;
            activeChart = null;
            Hit = null;
            if (chart != null && onElement != null)
                try { ComEventsHelper.Remove(chart.Raw, ChartEvents, 235, onElement); }
                catch (Exception e) { Console.Error.WriteLine("Chart unhook: " + e.Message); }
            onElement = null;
            chartLease?.Dispose();
            chartLease = null;
        }
        public void Dispose()
        {
            DetachChart();
            observedLease?.Dispose();
            foreach (var h in handlers)
                try { ComEventsHelper.Remove(app.Raw, Events, h.id, h.callback); }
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
                var timing = subscription.Timing;
                long nextTarget = 0;
                while (!stop.IsCancellationRequested)
                {
                    if (!Pump()) return;
                    long now = Environment.TickCount64;
                    if (now >= nextTarget)
                    {
                        nextTarget = now + 150;
                        if (ExcelWindow.Target() != root) break;
                    }
                    if (timing.CanProbe(now) || timing.CanSample(now))
                    {
                        long revision = timing.Revision;
                        if (app.Get("Ready") is not true)
                        {
                            timing.Changed(Environment.TickCount64);
                            Notify(new { @event = "selection_unavailable", message = "Excel 正在编辑或忙碌，结束后将自动恢复。已保留引用和草稿。" });
                        }
                        else if (revision == timing.Revision)
                        {
                            WorkbookAnchor.Verify(app, root);
                            if (revision == timing.Revision)
                            {
                                // Probe first even on heartbeats, before reading a full chart snapshot.
                                subscription.CheckFocus(revision);
                                timing.Probed(Environment.TickCount64);
                            }
                            if (revision == timing.Revision && timing.CanSample(Environment.TickCount64))
                            {
                                object? snapshot;
                                using (scope.Batch())
                                    snapshot = ExcelComClient.Selection(app, root, subscription.Hit,
                                        chart => revision == timing.Revision && ReferenceEquals(chart, subscription.HitChart));
                                if (snapshot == null) timing.Changed(Environment.TickCount64);
                                else if (timing.Sampled(revision, Environment.TickCount64)) Notify(snapshot);
                            }
                        }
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
