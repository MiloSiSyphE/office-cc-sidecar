using ExcelLive;
using System.Runtime.InteropServices;
using System.Text.Json;

internal static class VisibilityChecks
{
    internal static void Run()
    {
        int tests=0;
        void Check(bool ok,string why)
        {
            tests++;
            if (!ok) throw new Exception(why);
        }
        static Exception Fault()=>new COMException("Hidden unavailable (0x800A03EC)",unchecked((int)0x800A03EC));
        var hits=new List<string>();
        VisibilityResult Run(bool rows,int first,int size,Func<int,int,VisibilityMethod,object?> read)
        {
            hits.Clear();
            return VisibilityScan.Run("Raw",rows,first,size,read,hits.Add);
        }
        static object? Mixed(int a,int b,params int[] hidden)
        {
            int n=hidden.Count(i=>i>=a && i<=b);
            return n==0 ? false : n==b-a+1 ? true : null;
        }
        var raw=Run(true,1,145,(_,_,m)=>m==VisibilityMethod.Individual?false:throw Fault());
        Check(raw is {Address:"1:145",HiddenCount:0,KnownHidden:0,Probes:145,Axis:"rows"} && raw.Failure()==null,"raw rows");
        Check(!hits.Any() && raw.Errors.Length==0 && raw.Unknown.Length==0,"raw complete");
        var cols=Run(false,1,12,(_,_,_)=>false);
        Check(cols is {Address:"A:L",HiddenCount:0,Probes:12,Axis:"columns"},"raw columns");
        var nonContiguous=Run(true,1,145,(a,b,_)=>Mixed(a,b,5,9));
        Check(nonContiguous.HiddenCount==2 && hits.SequenceEqual(["5:5","9:9"]),"manual rows");
        var col=Run(false,1,12,(a,b,_)=>Mixed(a,b,3));
        Check(col.HiddenCount==1 && hits.SequenceEqual(["C:C"]),"manual column");
        var offset=Run(false,25,6,(a,b,_)=>Mixed(a,b,26,27,28));
        Check(offset is {Address:"Y:AD",HiddenCount:3} && hits.SequenceEqual(["Z:AB"]),"non-A1 contiguous column run");
        var group=Run(true,11,12,(a,b,_)=>Mixed(a,b,12,13,14,15,16,17,18,19));
        Check(group.HiddenCount==8 && hits.SequenceEqual(["12:19"]),"contiguous rows not counted as single row");
        var clean=Run(true,1,845,(_,_,method)=>method==VisibilityMethod.Address?false:throw Fault());
        Check(clean.HiddenCount==0 && clean.Probes==2 && clean.Errors.Length==1 && clean.Failure()==null,"second binding resolved");
        Check(clean.Errors[0] is {Code:"0x800A03EC",Rows:845,Cols:16384,Address:"1:845",Method:"Entire"},"failed request details");
        var individual=Run(true,1,145,(a,_,m)=>m==VisibilityMethod.Individual?(a==5 || a==9):throw Fault());
        Check(individual.HiddenCount==2 && hits.SequenceEqual(["5:5","9:9"]) && individual.Probes<200,"single-row fallback");
        var colFallback=Run(false,1,12,(a,_,m)=>m==VisibilityMethod.Individual?a==3:throw Fault());
        Check(colFallback.HiddenCount==1 && colFallback.HiddenSpans.SequenceEqual(["C:C"]),"single-column fallback");
        var partial=Run(true,4,12,(a,b,_)=>a<=7 && b>=7 ? throw Fault():Mixed(a,b,5,9));
        Check(partial.HiddenCount==null && partial.KnownHidden==2 && hits.SequenceEqual(["5:5","9:9"]),"preserve both sides of partial");
        Check(partial.Unknown.SequenceEqual(["7:7"]) && partial.Failure() is {Code:"0x800A03EC",Item:"隐藏行",Sheet:"Raw"},"precise unknown range");
        var json=JsonSerializer.SerializeToElement(partial,Program.Json);
        Check(json.GetProperty("hiddenCount").ValueKind==JsonValueKind.Null && json.GetProperty("knownHidden").GetInt32()==2 && json.GetProperty("errors")[0].GetProperty("code").GetString()=="0x800A03EC","wire unknown versus zero");
        var noData=Run(false,3,2,(_,_,_)=>null);
        Check(noData.HiddenCount==null && noData.Unknown.SequenceEqual(["C:D"]) && noData.Failure()?.Item=="隐藏列","null on single item stays unknown");
        var broken=Run(true,1,1048576,(_,_,_)=>throw Fault());
        Check(broken.Unknown.SequenceEqual(["1:1048576"]) && broken.Errors.Length<=VisibilityScan.MaxErrors && broken.Probes<=VisibilityScan.MaxErrors,"persistent COM failure bound");
        var busy=Run(false,1,12,(_,_,_)=>throw new COMException("busy",unchecked((int)0x800AC472)));
        Check(busy.Probes==1 && busy.HiddenCount==null && busy.Unknown.SequenceEqual(["A:L"]),"no repeated busy calls");
        var alternating=Run(true,1,1048576,(a,b,_)=>a==b?a%2==1:null);
        Check(alternating.HiddenCount==null && alternating.KnownHidden>0 && alternating.Probes==VisibilityScan.MaxProbes && alternating.Unknown.Length==1,"bounded mixed scan");
        var last=Run(false,16384,1,(_,_,m)=>m==VisibilityMethod.Individual);
        Check(last.HiddenCount==1 && last.Address=="XFD:XFD","last valid column");
        // Read the exact regression workbook and simulate an Excel build
        // that reports false for ALL aggregate Hidden reads.
        using var archive=System.IO.Compression.ZipFile.OpenRead(Path.Combine(AppContext.BaseDirectory,"HiddenRegression.xlsx"));
        using var xml=archive.GetEntry("xl/worksheets/sheet1.xml")!.Open();
        var root=System.Xml.Linq.XDocument.Load(xml).Root!;
        var rows=root.Descendants().Where(e=>e.Name.LocalName=="row" && (string?)e.Attribute("hidden")=="1").Select(e=>(int)e.Attribute("r")!).ToHashSet();
        var columns=root.Descendants().Where(e=>e.Name.LocalName=="col" && (string?)e.Attribute("hidden")=="1").SelectMany(e=>Enumerable.Range((int)e.Attribute("min")!,(int)e.Attribute("max")!-(int)e.Attribute("min")!+1)).ToHashSet();
        Check(rows.SetEquals([5,9]) && columns.SetEquals([3]),"original XML fixture");
        for(int pass=0;pass<3;pass++){
            if(pass==2){rows.Clear();columns.Clear();}
            var hr=Run(true,1,145,(a,b,_)=>a==b && rows.Contains(a));
            var hc=Run(false,1,12,(a,b,_)=>a==b && columns.Contains(a));
            Check(hr.HiddenCount==rows.Count && hr.HiddenSpans.SequenceEqual(pass==2?[]:new[]{"5:5","9:9"}),"mixed first, retry and unhide rows");
            Check(hc.HiddenCount==columns.Count && hc.HiddenSpans.SequenceEqual(pass==2?[]:new[]{"C:C"}),"mixed first, retry and unhide columns");
        }
        var issue=DiagnosisFailure.From("隐藏行","Raw",new InvalidOperationException("Excel Hidden: check (0x800A03EC) (0x800a03ec)",Fault()));
        Check(issue.Reason=="Excel Hidden: check" && issue.Code=="0x800A03EC","deduplicate code");
        Console.WriteLine($"{tests} visibility, partial scan and fallback checks passed.");
    }
}
