using System.Globalization;
using System.Reflection;

namespace ExcelLive;

internal sealed record VisibilityError(string Address,int Rows,int Cols,string Method,string Code);
internal sealed record VisibilityResult(string Sheet,string Axis,string Address,int? HiddenCount,
    int KnownHidden,string[] Unknown,int Probes,VisibilityError[] Errors,string[] HiddenSpans)
{
    internal DiagnosisFailure? Failure()
    {
        if (HiddenCount.HasValue) return null;
        string label=Axis=="rows"?"隐藏行":"隐藏列";
        string area=string.Join("、",Unknown.Take(4))+(Unknown.Length>4?" 等":"");
        return new(label,$"{area} 的状态未知，已确认隐藏 {KnownHidden}。请退出编辑状态后重新诊断。",
            Sheet,Errors.LastOrDefault()?.Code??"");
    }
}

internal enum VisibilityMethod { Entire, Address, Individual }
internal sealed class VisibilityProbeException(VisibilityError error,Exception inner)
    : Exception("Excel did not return Hidden.",inner)
{
    internal VisibilityError Error => error;
}

// Query the used extent only. A null returned for a mixed span provides no
// count. A rejected COM read provides no evidence that any member is visible.
internal static class VisibilityScan
{
    internal const int MaxProbes=768,MaxErrors=32;
    internal static string Span(bool rows,int first,int last)
    {
        string Label(int i)=>rows?i.ToString(CultureInfo.InvariantCulture):Cell.Column(i);
        return $"{Label(first)}:{Label(last)}";
    }

    internal static VisibilityResult Run(string sheet,bool rows,int start,int size,
        Func<int,int,VisibilityMethod,object?> read,Action<string> emit)
    {
        int end=checked(start+size-1);
        if (start<1 || size<1 || end>(rows?1048576:16384)) throw new ArgumentOutOfRangeException(nameof(size));
        int probes=0;
        bool busy=false;
        var hidden=new List<(int First,int Last)>();
        var unknown=new List<(int First,int Last)>();
        var errors=new List<VisibilityError>();
        bool Stop()=>busy || probes>=MaxProbes || errors.Count>=MaxErrors;
        static void Merge(List<(int First,int Last)> ranges,int first,int last)
        {
            if (ranges.Count>0 && ranges[^1].Last+1==first) ranges[^1]=(ranges[^1].First,last);
            else ranges.Add((first,last));
        }
        bool? Read(int first,int last,VisibilityMethod method)
        {
            if (Stop()) return null;
            probes++;
            try
            {
                if (read(first,last,method) is bool state) return state;
                if (first!=last) return null; // Excel's mixed value, not an error
                errors.Add(new(Span(rows,first,last),rows?1:1048576,rows?16384:1,method.ToString(),""));
            }
            catch(Exception ex) when (ex is not OutOfMemoryException)
            {
                busy=ReferenceState.Error(ex).State=="busy";
                errors.Add(ex is VisibilityProbeException e?e.Error:
                    new(Span(rows,first,last),rows?last-first+1:1048576,rows?16384:last-first+1,
                        method.ToString(),$"0x{ex.GetBaseException().HResult:X8}"));
            }
            return null;
        }
        void Visit(int first,int last)
        {
            if (Stop()) { Merge(unknown,first,last);return; }
            int prior=errors.Count;
            var result=Read(first,last,first==last?VisibilityMethod.Individual:VisibilityMethod.Entire);
            // A failing whole-span getter may be a range binding issue. Compare
            // with the old explicit address once, never retry a busy instance.
            if (!result.HasValue && errors.Count!=prior)
            {
                if (first==last) result=Read(first,last,VisibilityMethod.Entire);
                if (!result.HasValue && (first==last || first==start && last==end))
                    result=Read(first,last,VisibilityMethod.Address);
            }
            if (result.HasValue)
            {
                if (result.Value) Merge(hidden,first,last);
                return;
            }
            if (first==last || Stop()) { Merge(unknown,first,last);return; }
            if (errors.Count>prior && last-first<32)
            {
                for(int i=first;i<=last;i++) Visit(i,i);
                return;
            }
            int mid=(first+last)/2;
            Visit(first,mid);
            Visit(mid+1,last);
        }
        // Some Excel builds return false (the first member) for mixed
        // ranges. Prove every member on normal sheets, even after a false
        // aggregate. Never infer visibility from a failed or partial scan.
        if(size<=512)
        {
            for(int i=start;i<=end;i++){
                if(Stop()){Merge(unknown,i,end);break;}
                Visit(i,i);
            }
        }
        else Visit(start,end);
        foreach(var item in hidden) emit(Span(rows,item.First,item.Last));
        int count=hidden.Sum(r=>r.Last-r.First+1);
        return new(sheet,rows?"rows":"columns",Span(rows,start,end),unknown.Count==0?count:null,count,
            unknown.Select(r=>Span(rows,r.First,r.Last)).ToArray(),probes,errors.ToArray(),hidden.Select(r=>Span(rows,r.First,r.Last)).ToArray());
    }
}

internal sealed partial class ExcelComClient
{
    VisibilityResult Hidden(Com sheet,Com used,string name,bool rows,Action<string> emit)
    {
        int start=used.Int(rows?"Row":"Column");
        int anchor=used.Int(rows?"Column":"Row");
        int size=used.Object(rows?"Rows":"Columns").Int("Count");
        Cell Edge(int i)=>rows?new(i,anchor):new(anchor,i);
        object? Read(int first,int last,VisibilityMethod method)
        {
            using var lease=scope.Batch();
            string address=VisibilityScan.Span(rows,first,last);
            int height=rows?last-first+1:1048576,width=rows?16384:last-first+1;
            Com? range=null;
            try
            {
                range=method switch {
                    VisibilityMethod.Entire=>sheet.Range($"{Edge(first)}:{Edge(last)}").Object(rows?"EntireRow":"EntireColumn"),
                    VisibilityMethod.Individual=>sheet.Object(rows?"Rows":"Columns").Item(first),
                    _=>sheet.Range(address)
                };

                // Explicit PROPERTYGET avoids the combined METHOD/PROPERTYGET
                // dispatch that some Excel Range implementations reject.
                object? state=method==VisibilityMethod.Address?range.Get("Hidden"):scope.Keep(range.Raw.GetType().InvokeMember("Hidden",
                    BindingFlags.GetProperty|BindingFlags.Public|BindingFlags.Instance,null,range.Raw,null,
                    CultureInfo.GetCultureInfo(1033)));
                // Large ranges can be pruned only when total geometry agrees
                // with every member being visible or hidden. Heterogeneous
                // widths, heights, or a null result force subdivision.
                if(first==last || state is not bool hidden)return state;
                if(range.Get(rows?"Height":"Width") is not double total)return null;
                if(hidden)return total==0 ? true : null;
                if(rows){
                    if(range.Get("RowHeight") is not double each || each<=0)return null;
                    return Math.Abs(each*(last-first+1)-total)<0.01 ? false : null;
                }
                var firstCol=sheet.Object("Columns").Item(first);
                if(range.Get("ColumnWidth") is not double widthInChars || widthInChars<=0 ||
                    firstCol.Get("Width") is not double points || points<=0)return null;
                return Math.Abs(points*(last-first+1)-total)<0.01 ? false : null;
            }
            catch(Exception ex) when (ex is not OutOfMemoryException)
            {
                if (range!=null && ReferenceState.Error(ex).State!="busy")
                {
                    try {
                        address=range.Address();
                        height=range.Object("Rows").Int("Count");
                        width=range.Object("Columns").Int("Count");
                    } catch(Exception metadata) when (metadata is not OutOfMemoryException) {
                        // Keep the requested coordinates when Excel cannot describe the failed range.
                    }
                }
                throw new VisibilityProbeException(new(address,height,width,method.ToString(),
                    $"0x{ex.GetBaseException().HResult:X8}"),ex);
            }
        }
        return VisibilityScan.Run(name,rows,start,size,Read,emit);
    }
}
