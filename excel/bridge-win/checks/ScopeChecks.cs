using System.Text.Json;
using ExcelLive;

internal static class ScopeChecks
{
    static int checks;
    static void Check(bool ok,string message)
    {
        if(!ok) throw new Exception(message);
        checks++;
    }
    static string Reject(Action attempt,string message)
    {
        try { attempt(); }
        catch(Exception error) when(error is ArgumentException or InvalidOperationException) { checks++;return error.Message; }
        throw new Exception(message);
    }
    static JsonElement J(object data) => JsonSerializer.SerializeToElement(data);
    static Tool Find(string name)=>Tool.All.Single(t=>t.Name==name);
    static readonly Tool filters=Find("set_dashboard_filters");
    const string sheet="直播看板";
    static readonly JsonElement restore=J(new {sheet,B3="全站",E3="全部"});

    static void FilterChecks()
    {
        var all=J(new {sheet,B3="UK",E3="腕表",H3="W09",K3="W08",N3="支付单量",P3=0.1});
        filters.Validate(all);
        filters.Validate(restore);
        Check(FilterSpec.Parse(all).Length==6 && FilterSpec.Parse(restore).Length==2,"support all or some filters");
        Check(Operation.Describe(filters,restore) is {Mutating:true,Range:"B3,E3"},"journal includes only filter addresses");
        var status=Find("vba_project_status");
        Check(!status.Mutates && status.Fields.Length==0 && !Operation.Describe(status,J(new{})).Mutating,"read-only status probe");
        Reject(()=>status.Validate(J(new {module_name="X"})),"status never reads source");
        foreach(var bad in new object[]{new {sheet},new {B3="UK"},new {sheet,B3="CN"},new {sheet,B3="=UK"},
            new {sheet,E3="腕表 "},new {sheet,K3="W00"},new {sheet,H3="W13"},new {sheet,P3=-0.001},
            new {sheet,P3="0.1"},new {sheet,P3=1.001},new {sheet,N3="支付订单"},new {sheet,O3="预警线"},
            new {sheet,B3="全站",confirm=true},new {sheet,B3="全站",range="A1"}})
            Reject(()=>filters.Validate(J(bad)),"invalid filter target or value");
        foreach(var c in DashboardPlan.ControlSpec.Where(c=>c.Items!=null))
        {
            string text=string.Join(',',c.Items!);
            Check(FilterSpec.MatchesRule(c,3,text,null,0) && FilterSpec.MatchesRule(c,3,text.Replace(',',';'),null,0),
                "localized list separators");
            Check(!FilterSpec.MatchesRule(c,3,text+",extra",null,0) && !FilterSpec.MatchesRule(c,3,"=A:A",null,0)
                && !FilterSpec.MatchesRule(c,2,text,null,0),"reject altered rules");
        }
        var ratio=DashboardPlan.ControlSpec.Last();
        Check(FilterSpec.MatchesRule(ratio,2,"=0","1",1),"ratio bounds");
        Check(!FilterSpec.MatchesRule(ratio,2,"=0","100",1) && !FilterSpec.MatchesRule(ratio,2,"0","1",2) &&
            !FilterSpec.MatchesRule(ratio,2,"0","=99/99",1),"reject nonmatching and dynamic bounds");
        var cells=new Dictionary<string,object>{{"B3","UK"},{"E3","腕表"}};
        int writes=0;
        object Read(DashboardControl c)=>cells[c.Cell];
        void Write(DashboardControl c,object was,object next)
        {
            if(!Equals(cells[c.Cell],was)) throw new Exception("stale value");
            writes++;
            cells[c.Cell]=next;
        }
        var changes=FilterSpec.Parse(restore);
        Reject(()=>FilterSpec.Apply(changes,c=>c.Cell=="E3"?throw new InvalidOperationException("bad validation"):Read(c),Write),
            "invalid E3 must be found before B3");
        Check(writes==0 && Equals(cells["B3"],"UK"),"no writes on invalid input");
        Reject(()=>FilterSpec.Apply(changes,Read,(c,was,next)=>{
            if(c.Cell=="E3") throw new InvalidOperationException("COM busy");
            Write(c,was,next);
        }),"second write failure");
        Check(writes==2 && Equals(cells["B3"],"UK") && Equals(cells["E3"],"腕表"),"reverse first change when second fails");
        string failure=Reject(()=>FilterSpec.Apply(changes,Read,(c,was,next)=>{
            if(c.Cell=="E3") { cells["B3"]="DE";throw new InvalidOperationException("COM busy"); }
            Write(c,was,next);
        }),"concurrent edits");
        Check(Equals(cells["B3"],"DE") && failure.Contains("无法确认恢复 B3"),"never override manual edit with compensation");
        var updated=FilterSpec.Apply(changes,Read,Write);
        Check(updated.SequenceEqual(new[]{"B3","E3"}) && Equals(cells["B3"],"全站") && Equals(cells["E3"],"全部"),"restore both");
        Check(FilterSpec.Apply(changes,Read,Write).Length==0,"idempotent restore");
    }

    static void PlanChecks(DirectoryInfo dir)
    {
        string binding=BindingKey.Create(145);
        var identity=new WorkbookIdentity(145,81,"trial.xlsx",@"C:\a\trial.xlsx",51,binding);
        object Pin(string address,string role="target",string tab=sheet,object? item=null) => new {
            selection=new{workbook=identity.Name,workbookId=identity.Stamp,bindingId=binding,targetHwnd="145",sheet=tab,sheetId="id-"+tab,address,@object=item},
            role};
        int number=0;
        TurnJournal Turn(params object[] references)
        {
            var key=(++number).ToString();
            dir.CreateSubdirectory(key);
            File.WriteAllText(Path.Combine(dir.FullName,"current.txt"),key);
            var turn=new TurnJournal(dir.FullName);
            turn.SetState("sidecar-request.json",new {mode="auto",references,workbookId=identity.Stamp});
            return turn;
        }
        JsonElement Declare(params string[] addresses)=>J(new {mode="standard",reason="一起恢复筛选",write_targets=addresses});
        var plan=Declare(sheet+"!$b$3",sheet+"!E3");
        var b3=Pin("B3");
        var journal=Turn(b3);
        ReferencePlan.Choose(journal,J(new{mode="standard",reason="核对。"}));
        Reject(()=>ReferencePlan.Load(journal,filters,restore),"all edits need a declaration when pinned");
        foreach(string key in new[]{"A1","[foo]Raw!B3","Bad/name!A1","看板!A0","看板!A1:C3,D4","看板!A:A","!B3","看板!E3\n"})
            Reject(()=>ReferencePlan.Choose(journal,Declare(key)),"unsafe declaration "+key);
        Reject(()=>ReferencePlan.Choose(journal,Declare(sheet+"!B3",sheet+"!$B$3")),"duplicate canonical destination");
        Reject(()=>ReferencePlan.Choose(journal,Declare("Other!E3")),"no implicit worksheet switch");
        var result=J(ReferencePlan.Choose(journal,plan));
        var request=journal.ReadState("scope-request.json")!.Value;
        string id=request.GetProperty("requestId").GetString()!;
        Check(result.GetProperty("status").GetString()=="needs_scope" && id==result.GetProperty("requestId").GetString() &&
            request.GetProperty("missingTargets").GetArrayLength()==1 &&
            request.GetProperty("missingTargets")[0].GetString()=="直播看板!E3","one exact clarification");
        Check(request.GetProperty("expectedQuestion").GetString()=="确认追加修改范围直播看板!E3" &&
            request.GetProperty("expectedLabel").GetString()=="追加 E3 并继续","clickable scope option");
        Check(journal.ReadState("sidecar-plan.json")!.Value.GetProperty("write_targets")[0].GetString()=="直播看板!B3","canonical plan");
        Check(J(ReferencePlan.Choose(journal,plan)).GetProperty("requestId").GetString()==id,"same pending request");
        Reject(()=>ReferencePlan.Choose(journal,Declare(sheet+"!B3")),"cannot drop pending scope");
        var first=J(new {sheet,start_cell="B3",values=new[]{new[]{"全站"}}});
        Reject(()=>ReferencePlan.Load(journal,Find("write_range"),first),"even B3 alone stays untouched");
        Reject(()=>ReferencePlan.Load(journal,filters,restore),"unapproved filter update");
        Check(ReferencePlan.Load(journal,Find("read_range"),J(new{sheet,range="B3"}))!.References.Length==1,"read still available");
        journal.SetState("scope-approved.json",new {requestId=Guid.NewGuid().ToString("N")});
        Reject(()=>ReferencePlan.Load(journal,filters,restore),"unrelated approval");
        journal.SetState("scope-approved.json",new {requestId=id});
        var approved=ReferencePlan.Load(journal,filters,restore)!;
        Check(approved.References.Length==2 && approved.References[1].Address=="E3" && approved.References[1].Role=="target","append only approved range");
        approved.References[1].VerifyBook(identity);
        Reject(()=>approved.References[1].VerifyBook(identity with {BindingId=BindingKey.Create(145)}),"identity remains fixed");
        approved.Authorize(filters,restore,_=>false);
        Reject(()=>approved.Authorize(filters,J(new{sheet,B3="全站"}),_=>false),"do not split approved dashboard controls");
        Reject(()=>approved.Authorize(filters,J(new{sheet,B3="全站",E3="全部",H3="W09"}),_=>false),"extra filter not approved");
        Reject(()=>approved.Authorize(Find("format_range"),J(new{sheet,range="B3:E3",font_bold=true}),_=>false),"no implicit rectangle union");
        ReferencePlan.Choose(journal,J(new {mode="advanced",reason="核对联动。",dependencies=new[]{"筛选联动"}}));
        var expanded=ReferencePlan.Load(journal,filters,restore)!;
        expanded.Authorize(filters,restore,_=>false);
        Check(expanded.Mode=="advanced" && expanded.References.Length==2,"upgrade retains approved scope");
        File.Delete(Path.Combine(journal.Folder,"scope-request.json"));
        Reject(()=>expanded.Authorize(filters,restore,_=>false),"lost request blocks late writes");
        var other=Turn(b3,Pin("E3","source"));
        Reject(()=>ReferencePlan.Choose(other,plan),"read-only source cannot be reclassified as missing");
        Check(other.ReadState("scope-request.json")==null,"no expansion option for protected ranges");
        var fixedBoth=Turn(b3,Pin("E3"));
        ReferencePlan.Choose(fixedBoth,plan);
        ReferencePlan.Load(fixedBoth,filters,restore)!.Authorize(filters,restore,_=>false);
        Check(fixedBoth.ReadState("scope-request.json")==null,"known target batch needs no prompt");
        var twoCharts=Turn(Pin("","target",sheet,new{kind="chart",id="a",name="Refund"}),
            Pin("","target","图集",new{kind="chart",id="b",name="Sales"}));
        ReferencePlan.Choose(twoCharts,Declare());
        var tool=Find("modify_chart");
        JsonElement Edit(string tab,string name)=>J(new {sheet=tab,chart_name=name,title="周趋势"});
        var charts=ReferencePlan.Load(twoCharts,tool,Edit(sheet,"Refund"))!;
        charts.Authorize(tool,Edit(sheet,"Refund"),_=>false);
        charts.Authorize(tool,Edit("图集","Sales"),_=>false);
        Reject(()=>charts.Authorize(tool,Edit(sheet,"Sales"),_=>false),"chart identity includes sheet");
        Reject(()=>charts.Authorize(Find("write_range"),first,_=>false),"object role never grants cell edits");
        var later=Turn(b3);
        ReferencePlan.Choose(later,plan);
        later.SetState("scope-approved.json",new {requestId=id});
        Reject(()=>ReferencePlan.Load(later,filters,restore),"no cross-turn approvals");
    }

    internal static void Run()
    {
        FilterChecks();
        var root=Directory.CreateTempSubdirectory("scope-");
        try { PlanChecks(root); }
        finally { root.Delete(true); }
        Console.WriteLine($"{checks} scope, clarification, filter preflight, rollback and VBA probe checks passed.");
    }
}
