using ExcelLive;
using System.Text.Json;
using System.Runtime.InteropServices;

internal static class ReferenceChecks
{
    static int count;
    static void Verify(bool value,string label)
    {
        if(!value) throw new Exception(label);
        count++;
    }
    static void Refuse(Action callback,string label)
    {
        try {callback();}
        catch(Exception e) when(e is InvalidOperationException or ArgumentException) {count++;return;}
        throw new Exception(label);
    }
    static JsonElement Json(object value)=>JsonSerializer.SerializeToElement(value);
    static Tool Find(string name)=>Tool.All.Single(t=>t.Name==name);
    internal static void Run()
    {
        var root=Directory.CreateTempSubdirectory("excel-live-reference-");
        try { Test(root.FullName); }
        finally {root.Delete(true);}
        Console.WriteLine($"{count} task mode, reference identity and write guard checks passed.");
    }

    static void Test(string root)
    {
        var id=new WorkbookIdentity(121,18,"demo.xlsx",@"C:\tmp\demo.xlsx",51);
        object Pin(string sheet,string addr,string role="auto",object? obj=null)=>new {
            selection=new {workbook=id.Name,workbookId=id.Stamp,targetHwnd="121",sheet,sheetId="test-"+sheet,address=addr,@object=obj},
            role,alias=""
        };
        var raw=Pin("Raw","A1:L145","source");
        var weekly=Pin("周报","I1:K13");
        var style=Pin("图集","","style",new {kind="chart",name="LiveMix",id="shape:2",range="A1:H12"});
        var chart=Pin("直播看板","","auto",new {kind="chart",name="DashPayRefund",id="shape:3",range="D4:K16"});
        var standard=new {mode="standard",reason="仅比较两处引用。",roles=new[]{"source","source"}};
        var detailed=new {write_targets=Array.Empty<string>(),mode="advanced",reason="先核对数据，再调整看板图。",dependencies=new[]{"核对来源","保护样式参考","校验次轴"},roles=new[]{"source","source","style","target"}};
        int key=0;
        TurnJournal Begin(string mode,params object[] references) {
            string index=(++key).ToString();
            Directory.CreateDirectory(Path.Combine(root,index));
            File.WriteAllText(Path.Combine(root,"current.txt"),index);
            var journal=new TurnJournal(root);
            journal.SetState("sidecar-request.json",new {mode,references,workbookId=id.Stamp});
            return journal;
        }
        var first=Begin("auto");
        var read=Find("read_range");
        var modify=Find("modify_chart");
        var chartInput=Json(new {sheet="直播看板",chart_name="DashPayRefund",series_index=2,axis_group="secondary"});
        var readInput=Json(new {sheet="Raw",range="A1:B3"});
        var probe=Json(new {mode="standard",reason="核对活动工作簿。"});
        first.SetState("sidecar-request.json",new {mode="auto",references=Array.Empty<object>()});
        ReferencePlan.Choose(first,probe);
        Verify(ReferencePlan.Load(first,read,readInput)!.WorkbookId==null,"read-only check without workbook identity");
        Refuse(()=>ReferencePlan.Load(first,modify,chartInput),"missing workbook identity cannot fall back to active");
        Verify(!ReferencePlan.Load(first,read,readInput)!.Follow,"no implicit cursor preview");
        first.SetState("sidecar-request.json",new {mode="auto",follow=true,references=Array.Empty<object>(),workbookId=id.Stamp});
        Verify(ReferencePlan.Load(first,read,readInput)!.Follow,"explicit follow enables cursor preview");
        first.SetState("sidecar-request.json",new {mode="auto",follow=true,references=new[]{raw},workbookId=id.Stamp});
        Verify(!ReferencePlan.Load(first,read,readInput)!.Follow,"pinned references supersede follow");
        first=Begin("auto",raw,weekly);
        Refuse(()=>ReferencePlan.Load(first,read,readInput),"plan required before probing Excel");
        Refuse(()=>ReferencePlan.Choose(first,Json(new {mode="auto",reason="guess"})),"mode must be concrete");
        Refuse(()=>ReferencePlan.Choose(first,Json(new {mode="standard",reason="wrong",roles=new[]{"source"}})),"partial resolution");
        Refuse(()=>ReferencePlan.Choose(first,Json(new {mode="standard",reason="wrong",roles=new[]{"target","source"}})),"cannot repurpose source");
        Refuse(()=>ReferencePlan.Choose(first,Json(new {mode="standard",reason="multi\nline"})),"one sentence only");
        ReferencePlan.Choose(first,Json(standard));
        var simple=ReferencePlan.Load(first,read,readInput)!;
        Verify(simple.Mode=="standard" && simple.References.Length==2,"two pins can stay standard");
        simple.References[0].VerifyBook(id);
        foreach (var other in new[]{id with {Window=122},id with {Pid=19},id with {FullName=@"C:\else\demo.xlsx"}})
            Refuse(()=>simple.References[0].VerifyBook(other),"exact window/process/path");
        Refuse(()=>ReferencePlan.Load(first,Find("advanced_batch"),Json(new{})),"cannot run advanced tools before upgrade");
        var upgrade=Json(new {mode="advanced",reason="继续核验依赖。",dependencies=new[]{"跨表核对"}});
        ReferencePlan.Choose(first,upgrade);
        var expanded=ReferencePlan.Load(first,read,readInput)!;
        Verify(expanded.Mode=="advanced" && expanded.References.Length==2 && expanded.References[1].Role=="source","upgrade preserves references and roles");
        Refuse(()=>ReferencePlan.Choose(first,Json(standard)),"no silent downgrade");
        var second=Begin("standard",raw,weekly);
        Refuse(()=>ReferencePlan.Load(first,read,readInput),"stale turn");
        Refuse(()=>ReferencePlan.Choose(second,upgrade),"manual selection wins");
        ReferencePlan.Choose(second,Json(standard));
        var third=Begin("advanced",raw,weekly,style,chart);
        ReferencePlan.Choose(third,Json(new {mode="advanced",reason="review"}));
        Refuse(()=>ReferencePlan.Load(third,modify,chartInput),"require advanced dependencies");
        ReferencePlan.Choose(third,upgrade);
        Refuse(()=>ReferencePlan.Load(third,modify,chartInput),"unresolved roles");
        ReferencePlan.Choose(third,Json(detailed));
        var complex=ReferencePlan.Load(third,modify,chartInput)!;
        Verify(complex.Mode=="advanced" && complex.References.Length==4,"mixed reference plan");
        Verify(complex.Styles(Json(new {style_refs=new[]{"3"}}))[0].GetProperty("sheet").GetString()=="图集","style extraction from verified reference");
        Refuse(()=>complex.Styles(Json(new {style_refs=new[]{"1"}})),"not a style reference");
        Refuse(()=>complex.Styles(Json(new {style_refs=new[]{"5"}})),"unknown reference");
        complex.Created("临时表","CodeName1");
        Verify(complex.CreatedHere("临时表","CodeName1") && !complex.CreatedHere("临时表","CodeName2"),"track new sheet identity");
        void Permit(string name,object data,BoundReference[]? refs=null)
        {
            var args=data is JsonElement element?element:Json(data);
            var tool=Find(name);
            tool.Validate(args);
            ReferenceScope.Authorize(refs??complex.References,tool,args,s=>s=="临时表");
            count++;
        }
        Permit("modify_chart",chartInput);
        Permit("advanced_batch",new {sheet="直播看板",steps=new[]{new {action="series_axis",chart="DashPayRefund",series="退款金额率",axis="secondary"}}});
        Permit("format_range",new {sheet="临时表",range="A1",font_bold=true});
        Permit("read_range",readInput);
        Permit("manage_sheet",new {action="create",sheet_name="另表"});
        Refuse(()=>Permit("modify_chart",new {sheet="图集",chart_name="LiveMix",title="不要改动"}),"style is read only");
        Refuse(()=>Permit("modify_chart",new {sheet="直播看板",chart_name="Other",title="不可猜测"}),"wrong chart on right tab");
        Refuse(()=>Permit("format_range",new {sheet="Raw",range="A1",font_bold=true}),"source unchanged");
        Refuse(()=>Permit("format_range",new {sheet="直播看板",range="D5",font_bold=true}),"embedded chart does not grant access to underlying cells");
        Refuse(()=>Permit("write_range",new {sheet="周报",start_cell="J1",values=new[]{new[]{1}}}),"weekly read only");
        Refuse(()=>Permit("advanced_batch",new {sheet="图集",steps=new[]{new {action="series_axis",chart="LiveMix",series="退款金额率",axis="secondary"}}}),"advanced edits cannot bypass style guard");
        Refuse(()=>Permit("excel_object",new {action="set",sheet="图集",path=new[]{new[]{"ChartObjects","LiveMix"},new[]{"Chart"}},member="HasLegend",args=new[]{true}}),"native object style guard");
        Refuse(()=>Permit("vba_run_macro",new {macro_name="DoEdit"}),"unbounded macro cannot act on pinned targets");
        var range=new BoundReference(Json(Pin("看板","B2:D4")).GetProperty("selection"),"target");
        var protectedCell=new BoundReference(Json(Pin("看板","C3")).GetProperty("selection"),"source");
        BoundReference[] zones=[range,protectedCell];
        Permit("format_range",new {sheet="看板",range="B2:D2",font_bold=true},zones);
        Refuse(()=>Permit("format_range",new {sheet="看板",range="C3:C4",font_bold=true},zones),"overlap blocked");
        Refuse(()=>Permit("format_range",new {sheet="看板",range="B2:D2",autofit="columns"},zones),"column resize affects source");
        Refuse(()=>Permit("batch_write",new {sheet="看板",blocks=new[]{new{start_cell="B2",values=new[]{new[]{1}}},new{start_cell="C3",values=new[]{new[]{2}}}}},zones),"check all blocks");
        Refuse(()=>Permit("write_range",new {sheet="看板",start_cell="D4",values=new[]{new[]{1,2}}},zones),"matrix edges");
        Refuse(()=>Permit("advanced_batch",new {sheet="看板",restricted_ps="$sheet.Range('B3').RowHeight = 20"},zones),"restricted syntax cannot resize protected rows");
        var table=new BoundReference(Json(Pin("看板","A1","target",new {kind="table",name="Sales",range="A1:B4"})).GetProperty("selection"),"target");
        var pivot=new BoundReference(Json(Pin("看板","A1","target",new {kind="pivotTable",name="Region",range="A1:B4"})).GetProperty("selection"),"target");
        var moving=new BoundReference(Json(Pin("看板","","target",new {kind="chart",name="Trend",range="J5:M14"})).GetProperty("selection"),"target");
        Permit("modify_table",new {sheet="看板",table_name="Sales",action="style",name="TableStyleMedium2"},[table,protectedCell]);
        Refuse(()=>Permit("modify_table",new {sheet="看板",table_name="Sales",action="resize",range="A1:C4",confirm=true},[table,protectedCell]),"table would swallow source");
        Refuse(()=>Permit("modify_table",new {sheet="看板",table_name="Sales",action="add_column",column="Area"},[table,protectedCell]),"table would shift rows");
        Refuse(()=>Permit("modify_pivot",new {sheet="看板",pivot_name="Region",action="move",dest_cell="C3"},[pivot,protectedCell]),"pivot may expand over source");
        Refuse(()=>Permit("modify_chart",new {sheet="看板",chart_name="Trend",dest_range="A1:F7"},[moving,protectedCell]),"chart must not obscure source");
        Verify(BoundReference.Bounds("B:D")==Cell.Rectangle("B1:D1048576"),"whole columns");
        Verify(BoundReference.Bounds("$1:$3")==Cell.Rectangle("A1:XFD3"),"whole rows");
        foreach (int hr in new[]{unchecked((int)0x80010001),unchecked((int)0x800AC472),unchecked((int)0x8001010A)})
            Verify(ReferenceState.Error(new InvalidOperationException("wrapped",new COMException("rejected",hr))).State=="busy","busy is recoverable");
        Verify(ReferenceState.Error(new ReferenceChanged("changed")).State=="invalid","deleted object is invalid");
        var fourth=Begin("auto");
        ReferencePlan.Choose(fourth,Json(new {mode="advanced",reason="制作整页联动看板。",dependencies=new[]{"数据","公式","图表","验证"},roles=Array.Empty<string>()}));
        Verify(ReferencePlan.Load(fourth,read,readInput)!.Mode=="advanced","single message with no pinned references can be advanced");
    }
}
