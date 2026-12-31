using ExcelLive;
using System.Text.Json;
internal static class DashboardChecks
{
    public static void Run()
    {
        int runs=0;
        void Check(bool value){if(!value)throw new Exception($"Dashboard check {runs}");runs++;}
        var dashboard=Tool.All.Single(t=>t.Name=="build_live_dashboard");
        var polish=Tool.All.Single(t=>t.Name=="polish_dashboard");
        void Invalid(Tool t,object arguments){
            try{t.Validate(JsonSerializer.SerializeToElement(arguments));}
            catch(ArgumentException){runs++;return;}
            throw new Exception("Invalid operation accepted "+JsonSerializer.Serialize(arguments));
        }
        Check(polish.Mutates&&dashboard.Mutates);
        dashboard.Validate(JsonSerializer.SerializeToElement(new{sheet="直播看板",source_sheet="Raw",style_refs=new[]{"2","4"}}));
        polish.Validate(JsonSerializer.SerializeToElement(new{sheet="看板",range="A1:C14",title="A1:C1",amounts="B4:C14"}));
        Invalid(dashboard,new{sheet="a",source_sheet="A"});
        Invalid(dashboard,new{sheet="联动计算",source_sheet="明细"});
        Invalid(dashboard,new{sheet="看板",source_sheet="明细",style_refs=new[]{"0"}});
        Invalid(dashboard,new{sheet="看板",source_sheet="明细",calc_sheet="白|表"});
        Invalid(dashboard,new{sheet="看板",source_sheet="明细",style_refs=new[]{"1","1"}});
        Invalid(polish,new{sheet="Q",range="A1:C30",title="B1:D1"});
        Invalid(polish,new{sheet="Q",range="A1:Z301"});
        Invalid(polish,new{sheet="Q",range="A1:C2",amounts="A1:B3"});
        Invalid(polish,new{sheet="Q",range="A1:C2",command="save"});
        var plan=new DashboardPlan("Data's","看板","联动计算",145);
        Check(plan.Board.Values.Count(s=>s.StartsWith('='))==72);
        Check(plan.Calc.Values.Count(s=>s.StartsWith('='))==131);
        Check(plan.Calc["B10"].Contains("'Data''s'!$K$2:$K$145"));
        Check(plan.Controls.Length==6&&plan.Controls.Count(t=>t.Items!=null)==5);
        Check(plan.Controls.All(c=>!plan.Board.ContainsKey(c.Cell)));
        Check(plan.Controls.Select(c=>c.Cell).Distinct().Count()==6);
        Check(plan.Board["E8"]=="=E6-E7");
        Check(plan.Calc["H10"].Contains("F10"));
        Check(plan.Board.Keys.All(a=>Cell.Parse(a).Row is <10 or >22));
        foreach(var (items,area) in new[]{(plan.Board,DashboardPlan.Canvas),(plan.Calc,DashboardPlan.Helper)}){
            var (_,end)=Cell.Rectangle(area);
            Check(items.Keys.All(a=>Cell.Parse(a).Row<=end.Row&&Cell.Parse(a).Col<=end.Col));
            Check(items.Values.All(text=>!text.Contains("#REF!")&&!text.Contains('[')));
        }
        var rows=new object?[][] {DashboardPlan.Headers,["L1",1,"W09","S01","UK","腕表",1,1,1,26.0,500.0,0.0]};
        DashboardPlan.RequireSource(rows);
        rows[1][4]="外站";
        try {DashboardPlan.RequireSource(rows);throw new Exception("Unknown site accepted.");}catch(ArgumentException){runs++;}
        // The model can rely directly on the verified result: serializing to
        // MCP must preserve false rather than omitting it or treating it as zero.
        var props=new Dictionary<string,object?>{
            ["Zoom"]=false,["FitToPagesWide"]=1d,["FitToPagesTall"]=1,
            ["Orientation"]=(short)2,["CenterHorizontally"]=true,["PrintArea"]="$A$1:$P$35"
        };
        var settings=DashboardReport.Print(key=>props[key],"A1:P35");
        Check(settings.Verified && settings.Failure==null && settings.Zoom is false);
        var wire=JsonSerializer.SerializeToElement(settings,ExcelLive.Program.Json);
        Check(wire.GetProperty("zoom").ValueKind==JsonValueKind.False);
        Check(wire.GetProperty("fitToPagesWide").GetInt32()==1 && wire.GetProperty("orientation").GetInt32()==2);
        Check(!DashboardReport.Print(key=>props[key],"A1:K30").Verified);
        Check(!DashboardReport.Print(key=>key=="Zoom"?100:props[key]).Verified);
        Check(!DashboardReport.Print(key=>key=="PrintArea"?"":props[key]).Verified);
        Check(!DashboardReport.Print(key=>key=="PrintArea"?"A1:P35,Q1:Q3":props[key]).Verified);
        Check(!DashboardReport.Print(key=>key=="FitToPagesWide"?2:props[key]).Verified);
        Check(!DashboardReport.Print(key=>key=="Orientation"?1:props[key]).Verified);
        Check(!DashboardReport.Print(key=>key=="CenterHorizontally"?false:props[key]).Verified);
        var missing=DashboardReport.Print(key=>key=="Zoom"?throw new InvalidOperationException("printer"):props[key]);
        Check(!missing.Verified&&missing.Zoom==null&&missing.FitToPagesTall is 1&&missing.Failure!.Contains("Zoom"));
        var automatic=DashboardReport.Print(k=>k=="FitToPagesTall"?false:props[k]);
        Check(!automatic.Verified && automatic.FitToPagesTall is false);
        var off=DashboardReport.Print(_=>null);
        Check(!off.Verified && off.PrintArea==null && off.FitToPagesWide==null && off.CenterHorizontally==null);
        try{
            DashboardReport.Print(_=>throw new System.Runtime.InteropServices.COMException("busy",unchecked((int)0x800AC472)));
            throw new Exception("Busy Excel mistaken for unavailable print driver.");
        }catch(System.Runtime.InteropServices.COMException){runs++;}
        Check(DashboardReport.Contrast("#ffffff","#000000")==21);
        Check(DashboardReport.Contrast("#3490D4","#3490D4")==1);
        Check(Math.Abs(DashboardReport.Contrast("#FF0000","#FFFFFF")-3.99848)<0.0001);
        Check(!DashboardReport.Sample("A1","#777777","#FFFFFF").Passed);
        Check(DashboardReport.Sample("A1","#767676","#FFFFFF").Passed);
        Check(DashboardReport.LegibleInk("#142F4E","#FFFFFF")=="#142F4E");
        foreach(var pair in new[]{("#087C79","#E3F4F2"),("#B84919","#FFF0E6"),("#F3F3AB","#EBF1FE"),("#222222","#000000")})
            Check(DashboardReport.Sample("E6",DashboardReport.LegibleInk(pair.Item1,pair.Item2),pair.Item2).Passed);
        Check(DashboardReport.FitZoom(100,730,1200)==60);
        Check(DashboardReport.FitZoom(100,1200,1200)==100);
        Check(DashboardReport.FitZoom(80,200,1200)==40);
        Check(DashboardReport.FitZoom(35,200,1200)==35);
        Check(DashboardReport.FitZoom(60,1250,1200)==60);
        try {DashboardReport.FitZoom(100,double.NaN,1600);throw new Exception("Invalid visible width accepted.");}
        catch(ArgumentException){runs++;}
        Console.WriteLine($"{runs} dashboard scope, controls, layout, formula, print, contrast and zoom checks passed.");
    }
}
