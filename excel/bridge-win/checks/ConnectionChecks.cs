using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using ExcelLive;

internal static class ConnectionChecks
{
    const int Busy = unchecked((int)0x8001010A);
    const int Disconnected = unchecked((int)0x80010108);
    const int Failed = unchecked((int)0x80004005);

    sealed class Point(List<string> calls, params int[] results) : IConnectionPoint
    {
        int attempts;

        public void Unadvise(int cookie)
        {
            calls.Add($"unadvise:{cookie}");
            int hr = results[Math.Min(attempts++, results.Length - 1)];
            if (hr != 0) throw new COMException("unadvise test", hr);
        }

        public void Advise(object sink, out int cookie) => throw new NotSupportedException();
        public void EnumConnections(out IEnumConnections enumerator) => throw new NotSupportedException();
        public void GetConnectionPointContainer(out IConnectionPointContainer container) => throw new NotSupportedException();
        public void GetConnectionInterface(out Guid iid) => throw new NotSupportedException();
    }

    internal static void Run()
    {
        int count = 0;
        void Check(bool condition, string message)
        {
            if (!condition) throw new Exception(message);
            count++;
        }

        var calls = new List<string>();
        ExcelEventConnection Connection(params int[] results) => new(new Point(calls, results), 42,
            () => calls.Add("release"), () => calls.Add("pump"));
        var connection = Connection(Busy, Busy, 0);
        connection.Dispose();
        connection.Dispose();
        Check(calls.SequenceEqual(["unadvise:42", "pump", "unadvise:42", "pump", "unadvise:42", "release"]),
            "retry Unadvise with the same cookie, release the connection point once");

        calls.Clear();
        Connection(unchecked((int)0x80040200)).Dispose();
        Check(calls.SequenceEqual(["unadvise:42", "release"]), "CONNECT_E_NOCONNECTION confirms the cookie is inactive");
        foreach (int error in new[] { Failed, Disconnected, Busy })
        {
            calls.Clear();
            try { Connection(error).Dispose(); throw new Exception("Unadvise failure was hidden"); }
            catch (ExcelCleanupException e)
            {
                Check(e.InnerException?.HResult == error && calls.Last() == "release", "report cleanup failure after releasing the proxy");
                Check(calls.Count(c => c == "unadvise:42") == (error == Busy ? 10 : 1), "retry only transient errors with a fixed bound");
            }
        }

        int notifications = 0;
        IExcelAppEventsSink app = new ExcelAppEventsSink(() => notifications++);
        var argument = new object();
        app.SheetSelectionChange(argument, argument);
        app.WindowActivate(argument, argument);
        app.SheetActivate(argument);
        Check(notifications == 3, "application events notify without operating on event arguments");
        ChartHit? hit = null;
        IExcelChartEventsSink chart = new ExcelChartEventsSink((id, series, point) => hit = ChartHit.Decode(id, series, point));
        chart.Select(3, 2, 7);
        Check(hit == new ChartHit(2, 7), "chart sink forwards the selected point");
        if (OperatingSystem.IsWindows())
        {
            Check(Dispatches(app, typeof(IExcelAppEventsSink).GUID), "application sink exposes the native outgoing interface");
            Check(Dispatches(chart, typeof(IExcelChartEventsSink).GUID), "chart sink exposes the native outgoing interface");
        }
        Console.WriteLine($"{count} COM event lifecycle checks passed.");
    }

    [System.Runtime.Versioning.SupportedOSPlatform("windows")]
    static bool Dispatches(object sink, Guid iid)
    {
        nint dispatch = Marshal.GetIDispatchForObject(sink);
        try
        {
            int hr = Marshal.QueryInterface(dispatch, ref iid, out nint outgoing);
            if (outgoing != 0) Marshal.Release(outgoing);
            return hr == 0;
        }
        finally { Marshal.Release(dispatch); }
    }
}
