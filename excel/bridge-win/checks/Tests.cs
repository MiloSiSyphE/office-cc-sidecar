using ExcelLive;
using System.Text.Json;
using System.Runtime.InteropServices;

internal static class AlgoTests
{
    static int tests;
    static void Check(bool condition, string name)
    {
        tests++;
        if(!condition) throw new Exception(name);
    }
    static void Throws(Action action, string name)
    {
        try { action(); } catch(ArgumentException) { tests++; return; }
        throw new Exception(name);
    }
    static void CheckSelectionTiming()
    {
        var timing = new SelectionWatchTiming(1000);
        Check(!timing.CanProbe(1159) && !timing.CanSample(1159), "initial selection waits for a quiet interval");
        timing.Probed(1160);
        Check(timing.CanSample(1160) && timing.Sampled(timing.Revision, 1160), "stable initial sample is published");
        Check(!timing.CanProbe(1479) && timing.CanProbe(1480), "chart focus polling recovers missing events");
        Check(!timing.CanSample(3659) && timing.CanSample(3660), "heartbeat refreshes an unchanged selection");
        timing.Changed(1400);
        var first = timing.Revision;
        timing.Changed(1460);
        Check(!timing.CanProbe(1619) && !timing.CanSample(1619), "activation events extend the quiet interval");
        Check(!timing.Sampled(first, 1620) && timing.CanProbe(1620), "a reentrant event discards the old snapshot");
        timing.Probed(1620);
        timing.Changed(1620);
        Check(!timing.CanSample(1779) && timing.CanProbe(1780), "a newly observed chart waits for a second probe");
        Check(timing.Sampled(timing.Revision, 1780) && !timing.CanSample(1781), "stable chart is published and pending sampling clears");
    }

    public static void Main()
    {
        VisualChecks.Run();
        TurnChecks.Run();
        AnchorChecks.Run();
        RegistrationChecks.Run();
        ConnectionChecks.Run();
        StyleChecks.Run();
        SampleChecks.Run();
        BatchChecks.Run();
        VisibilityChecks.Run();
        ReferenceChecks.Run();
        ScopeChecks.Run();
        AdvancedChecks.Run();
        DashboardChecks.Run();
        DeliveryChecks.Run();
        HostChecks.Run();
        Check(ChartHit.Decode(3,2,7)==new ChartHit(2,7),"chart hit point");
        Check(ChartHit.Decode(0,1,0)==new ChartHit(1,0),"series label");
        Check(ChartHit.Decode(1,1,2)==null,"axis ignored");
        Check(ChartHit.Decode(3,-1,8)==null,"missing series");
        CheckSelectionTiming();
        Check(Tool.All.Length==49 && Tool.All.DistinctBy(t=>t.Name).Count()==49,"all tools");
        Tool Spec(string name)=>Tool.All.Single(t=>t.Name==name);
        JsonElement Json(string json)=>JsonSerializer.Deserialize<JsonElement>(json);
        Spec("excel_object").Validate(Json("""{"action":"get","sheet":"经营总览","member":"ChartType","path":[["ChartObjects","Chart 1"],["Chart"]]}"""));
        Throws(()=>Spec("excel_object").Validate(Json("""{"action":"get","path":[[1]]}""")),"invalid path");
        Throws(()=>Spec("modify_chart").Validate(Json("""{"sheet":"X","chart_name":"Y","series_index":-1}""")),"bad series index");
        Throws(()=>Spec("modify_pivot").Validate(Json("""{"sheet":"X","action":"refresh"}""")),"missing pivot name");
        Throws(()=>Spec("edit_range").Validate(Json("""{"sheet":"X","range":"A1","action":"delete_up","confirm":"yes"}""")),"confirmation must be boolean");
        foreach(var name in new[]{"A1", "Z10000", "AA1", "AZ2", "ZZ7", "AAA999999", "XFD1048576"})
            Check(Cell.Parse(name).ToString() == name, name);
        Check(Cell.Parse("$c$5") == new Cell(5,3),"dollar");
        foreach(var bad in new[]{"", "XFE1","A1048577","A0","XFD1048576:A2","B2:D30:Z4","A1!B3","A1    ","A1\n"})
            Throws(()=> Cell.Rectangle(bad), bad);
        Check(Cells.OleColor("#1122FF") == 0xFF2211, "color");
        Throws(()=> Cells.OleColor("#12FF8"),"color invalid");
        var a=Array.CreateInstance(typeof(object),[2,3],[1,1]);
        a.SetValue(42.0,1,1);a.SetValue(-2146826265,2,3);
        var result=Cells.Matrix(a,2,3);
        Check((double)result[0][0]! == 42.0,"first in 1-based matrix");
        Check((string)result[1][2]! == "#REF!", "last in 1-based matrix");
        Check(Cells.Error(new ErrorWrapper(2023))=="#REF!","error wrapper");
        Check(Cells.Error(-2146826281)=="#DIV/0!","error integer");
        Check(Cells.Error(-2146826273)=="#VALUE!","error integer");
        Check(Cells.Error(-2146826259)=="#NAME?","error integer");
        Check(Cells.Error(-2146826246)=="#N/A","error integer");
        Check(Cells.Error(2023.0)==null, "numeric year");
        Check(Cells.Matrix(null,1,1)[0][0] == null,"null single");
        var matrix=JsonDocument.Parse("[[123,\"=D1\",null],[false,true,\"中文\"]]").RootElement;
        Check((string)Cells.Input(matrix,false)[0,1]! == "'=D1", "literal");
        Check((string)Cells.Input(matrix,true)[0,1]! == "=D1", "formula");
        Check(ChartRules.TypeId("column")==51 && ChartRules.TypeId("line")==4 &&
              ChartRules.TypeId("bar")==57 && ChartRules.TypeId("pie")==5,"chart types");
        Throws(()=> ChartRules.TypeId("scatter"),"unsupported type");
        Throws(()=> ChartRules.Source(null,null,"line"),"absent source");
        Throws(()=> ChartRules.Source("A1:B3","testPivot","bar"),"ambiguous source");
        Throws(()=> ChartRules.Source("A1:C3",null,"pie"),"multi series pie");
        Throws(()=> ChartRules.Source("A1:A4",null,"bar"),"no data series");
        Throws(()=> ChartRules.Source("A1:B1",null,"line"),"header only");
        Throws(()=> ChartRules.Source("A1:B32002",null,"column"),"too many points");
        ChartRules.Source("B2:D14",null,"line");
        ChartRules.Source(null,"Net","column");
#pragma warning disable CA1416
        // The host is intentionally a different process. Excel attachment must
        // stop at its own frame, regardless of who owns the top-level window.
        static (uint, string, nint) Node(nint h) => h switch
        {
            1 => (21, "Tauri", 0),
            2 => (43, "XLMAIN", 1),
            3 => (43, "XLDESK", 2),
            4 => (43, "EXCEL7", 3),
            5 => (55, "EXCEL7", 3),
            6 => (43, "XLMAIN", 0),
            7 => (43, "EXCEL7", 6),
            _ => (0, "", 0)
        };
        Check(ExcelWindow.OwnsPane(2,43,4,Node), "hosted Excel pane");
        Check(ExcelWindow.OwnsPane(6,43,7,Node), "independent Excel pane");
        Check(!ExcelWindow.OwnsPane(1,43,4,Node), "host is not Excel");
        Check(!ExcelWindow.OwnsPane(2,43,5,Node), "foreign pane excluded");
        Check(!ExcelWindow.OwnsPane(2,43,7,Node), "other frame excluded");
        Check(!ExcelWindow.OwnsPane(2,43,3,Node), "only EXCEL7 exposes native OM");
        Check(!ExcelWindow.OwnsPane(2,55,4,Node), "stale process excluded");
        string[] names=ExcelComClient.Dependencies("=SUM('Q3 销售'!B2, Sheet2!A1, 'Who''s here'!C12,明细!A1, \"hidden!A2\", #REF!)").ToArray();
        Console.WriteLine(string.Join('|', names));
        Check(names.SequenceEqual(["Q3 销售","Sheet2","Who's here","明细"]), "references");
#pragma warning restore CA1416
        Console.WriteLine($"{tests} checks passed.");
    }
}
