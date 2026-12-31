using ExcelLive;
using System.Text.Json;
using System.Runtime.InteropServices;

internal static class DeliveryChecks
{
    static int n;
    static void Check(bool ok,string what){ if(!ok)throw new Exception(what);n++; }
    static JsonElement J(object input)=>JsonSerializer.SerializeToElement(input,ExcelLive.Program.Json);
    static void Reject(Action action,string what){
        try{action();}catch(ArgumentException){n++;return;}
        throw new Exception(what);
    }
    internal static void Run()
    {
        var tool=Tool.All.Single(t=>t.Name=="check_presentation");
        Check(!tool.Mutates,"read only");
        var colors=J(new { color_pairs=new[]{"#000000/#FFFFFF","#abcdef/#ABCDEF"} });
        tool.Validate(colors);
        var r=J(PresentationCheck.ColorsOnly(colors));
        var list=r.GetProperty("contrast").GetProperty("samples");
        Check(list[0].GetProperty("ratio").GetDouble()==21 && list[0].GetProperty("passed").GetBoolean(),"black on white");
        Check(list[1].GetProperty("ratio").GetDouble()==1 && !list[1].GetProperty("passed").GetBoolean(),"no contrast");
        Check(r.GetProperty("printSetup").ValueKind==JsonValueKind.Null && r.GetProperty("status").GetString()=="partial","no invented print setup");
        var sheet=J(new {sheet="仪表板"});
        tool.Validate(sheet);
        var print=new DashboardPrint(true,false,1,1,2,true,"$A$1:$P$35",null);
        var onlyPage=J(PresentationCheck.Results(sheet,print));
        Check(onlyPage.GetProperty("contrast").ValueKind==JsonValueKind.Null && onlyPage.GetProperty("printSetup").GetProperty("zoom").ValueKind==JsonValueKind.False,"no invented colors");
        Check(onlyPage.GetProperty("status").GetString()=="complete","verified");
        foreach(var bad in new object[]{new{},new{sheet="[x]Raw"},new{sheet="Raw",member="Run"},new{color_pairs=new[]{"#123456/invalid"}},
            new{color_pairs=new[]{"#000000/#FFFFFF\n"}},new{color_pairs=Enumerable.Repeat("#000000/#FFFFFF",33).ToArray()},new{color_pairs=Array.Empty<string>()}})
            Reject(()=>tool.Validate(J(bad)),"color validation");
        int count=0,validated=0,wait=0;
        WriteReadiness.Wait(()=>true,()=>validated++,_=>wait++);
        Check(wait==0&&validated==0,"ready immediately");
        WriteReadiness.Wait(()=>++count==3,()=>validated++,ms=>wait+=ms);
        Check(wait==250&&count==3&&validated==1,"revalidate when ready");
        count=0;
        var busy=new COMException("0x800AC472",unchecked((int)0x800AC472));
        WriteReadiness.Wait(()=>++count==1?throw busy:true,()=>validated++,_=>{});
        Check(count==2&&validated==2,"rejected probe only");
        count=wait=0;
        try{
            WriteReadiness.Wait(()=>{count++;return false;},()=>validated++,ms=>wait+=ms);
            throw new Exception("must stop");
        }catch(InvalidOperationException e){
            Check(ReferenceState.Error(e)==ReferenceState.Busy && wait==2650&&count==9&&validated==2,"bounded wait");
        }
        count=0;
        try{
            WriteReadiness.Wait(()=>++count>1,()=>throw new ReferenceChanged("changed"),_=>{});
            throw new Exception("must stop on switch");
        }catch(ReferenceChanged){ Check(count==2,"no retry on switch"); }
        count=0;
        try{
            WriteReadiness.Wait(()=>{count++;throw new ArgumentException("bad call");},()=>validated++,_=>{});
            throw new Exception("must fail");
        }catch(ArgumentException){ Check(count==1,"no retry on unrelated error"); }
        var detail=WriteReadiness.Explain(new InvalidOperationException("看板未完成。已成功：创建看板。0x800AC472",busy));
        Check(detail.Contains("创建看板")&&detail.Split("0x800AC472").Length==2,"preserve steps and code once");
        var dir=Directory.CreateTempSubdirectory("sidecar061-");
        try{
            TurnJournal At(int index){
                Directory.CreateDirectory(Path.Combine(dir.FullName,index.ToString()));
                File.WriteAllText(Path.Combine(dir.FullName,"current.txt"),index.ToString());
                return new TurnJournal(dir.FullName);
            }
            var turn=At(1);
            Check(!turn.IsDelivered("Board",()=>"id1"),"no inherited board");
            turn.Delivered("Board","id1");
            Check(turn.IsDelivered("board",()=>"id1")&&!turn.IsDelivered("Other",()=>"id1"),"only exact sheet");
            try{turn.IsDelivered("Board",()=>"id2");throw new Exception("changed sheet accepted");}
            catch(ReferenceChanged){Check(true,"replaced sheet");}
            var patch=new RangeStyle(J(new{range="E6:E8",font_bold=true,number_format="#,##0.00"}));
            Check(!TurnJournal.KeepCardFormat(false,"E6:E8",patch),"unrelated format unchanged");
            Check(!TurnJournal.KeepCardFormat(true,"E26:E31",patch),"outside cards");
            Check(TurnJournal.KeepCardFormat(true,"$A$5:$G$8",patch)&&patch.Range.Count==0&&patch.Font.Count==1,"skip number format only");
            Check(!At(2).IsDelivered("Board",()=>"id1"),"next turn user edits are not blocked");
        }finally{dir.Delete(true);}
        Console.WriteLine($"{n} presentation and write readiness checks passed.");
    }
}
