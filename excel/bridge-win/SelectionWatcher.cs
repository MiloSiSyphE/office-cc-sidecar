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

    sealed class Subscription : IDisposable
    {
        readonly Com app;
        readonly ExcelEventConnection appEvents;
        ExcelEventConnection? chartEvents;
        public SelectionWatchTiming Timing { get; } = new(Environment.TickCount64);
        ComScope? observedLease, chartLease;
        Com? observedChart, activeChart;
        string? focus;
        public ChartHit? Hit { get; private set; }
        public object? HitChart => activeChart?.Raw;

        public Subscription(Com app)
        {
            this.app = app;
            appEvents = ExcelEventConnection.Connect(app.Raw, typeof(IExcelAppEventsSink), new ExcelAppEventsSink(Dirty));
        }

        // Office owns the event arguments. Callbacks only mark the selection dirty.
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
                var sink = new ExcelChartEventsSink((element, series, point) =>
                {
                    if (!ReferenceEquals(activeChart, chart)) return;
                    Hit = ChartHit.Decode(element, series, point);
                    Dirty();
                });
                try { chartEvents = ExcelEventConnection.Connect(chart.Raw, typeof(IExcelChartEventsSink), sink); }
                catch (Exception e) { Console.Error.WriteLine("Chart.Select: " + e.Message); }
            }
            finally { fresh?.Dispose(); }
        }

        void DetachChart()
        {
            activeChart = null;
            Hit = null;
            try { chartEvents?.Dispose(); }
            finally
            {
                chartEvents = null;
                chartLease?.Dispose();
                chartLease = null;
            }
        }
        public void Dispose()
        {
            using var events = appEvents;
            try { DetachChart(); }
            finally { observedLease?.Dispose(); }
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

    internal static void WaitForMessages()
    {
        MsgWaitForMultipleObjectsEx(0, 0, 50, 0x04FF, 4);
        Pump();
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
            catch (Exception e) when (e is not ExcelCleanupException and not IOException)
            {
                if (stop.IsCancellationRequested) return;
                var state=ReferenceState.Error(e);
                Notify(new { @event = "selection_unavailable", message = state.State=="busy" ?
                    "Excel 正在编辑或忙碌，结束后将自动恢复。已保留引用和草稿。" : e.Message });
                stop.WaitHandle.WaitOne(650);
            }
        }
    }
}
