using System.Text.RegularExpressions;
using System.Text.Json.Nodes;
using J=System.Text.Json.Nodes.JsonObject;

internal sealed class Clarification(J request,string? binding,string question)
{
    public readonly string Id=Guid.NewGuid().ToString("N");
    public readonly string? Binding=binding;
    public readonly string Question=question;
    public readonly string Original=request.S("prompt");
    readonly Dictionary<int,string> choices=References(request).ToDictionary(r=>r.I("refNo"),Identity);

    static IEnumerable<J> References(J request)=>(request["references"] as JsonArray??new()).OfType<J>()
        .Where(r=>!r.B("missing"));
    static string Identity(J reference)=>reference.I("slideId")+":"+string.Join(",",
        (reference["shapes"] as JsonArray??new()).OfType<J>().Select(s=>s.I("id")).Order());
    public bool SameTarget(J request,int chosen)=>choices.TryGetValue(chosen,out string? previous)
        &&References(request).Any(r=>r.I("refNo")==chosen&&Identity(r)==previous);

    const string ReferencesPattern=@"@([1-9]\d*)(?!\d)";
    const string Choice=@"(?:(?:请|只|仅|就|是)\s*)*(?:选(?:择)?|(?:修|更)?改(?:成|为)?|编辑|替换|移动|删除|调整|用|将|把)?";
    static readonly Regex bare=new(@"^\s*"+Choice+@"\s*@([1-9]\d*)\s*[。.!！]?\s*$");
    static readonly Regex edit=new(@"(?:改|编辑|替换|移动|删除|调整|更新|套用|对齐|应用|移到|使用|设为|换成|改成|把|将)");
    static readonly Regex protection=new(@"保留|保持|保护|不动|不改|不变|别改|不要改|别动|不要动|不要编辑|无需修改|仅供参考|只作参考|勿动");
    static readonly Regex uncertain=new(@"不确定|还没想好|或者|还是|皆可|都可以|都要改|都改|不是|[？?]");
    static readonly Regex fresh=new(@"^\s*(?:新任务|另一个任务|改做|先不改|先不用|取消|新建|新增|创建|导出|查看|读出|列出|给我看)");
    public static (int? Target,bool IsBare,bool IsNew) Parse(string reply)
    {
        if(fresh.IsMatch(reply))return (null,false,true);
        if(uncertain.IsMatch(reply))return (null,false,false);
        var one=bare.Match(reply);
        if(one.Success&&int.TryParse(one.Groups[1].Value,out int direct))return (direct,true,false);
        var targeted=new HashSet<int>();
        var protectedRefs=new HashSet<int>();
        foreach(string clause in Regex.Split(reply,@"[，,。！？；;\r\n]+")){
            var refs=Regex.Matches(clause,ReferencesPattern).Select(m=>m.Groups[1].Value)
                .Select(n=>int.TryParse(n,out int id)?id:0).Where(n=>n>0);
            if(protection.IsMatch(clause)){protectedRefs.UnionWith(refs);continue;}
            if(edit.IsMatch(clause))targeted.UnionWith(refs);
        }
        return targeted.Count==1&&!protectedRefs.Contains(targeted.First())
            ?(targeted.First(),false,false):(null,false,false);
    }
}
