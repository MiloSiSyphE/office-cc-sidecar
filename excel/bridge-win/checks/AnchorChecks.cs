using ExcelLive;

internal static class AnchorChecks
{
    internal static void Run()
    {
        int count=0;
        void Check(bool condition,string label)
        {
            if(!condition) throw new Exception(label);
            count++;
        }
        void Reject(Action action,string label)
        {
            try { action(); }
            catch(InvalidOperationException) { count++;return; }
            throw new Exception(label);
        }
        nint hwnd=123,other=456;
        var id=BindingKey.Create(hwnd);
        var second=BindingKey.Create(hwnd);
        Check(id.Length==32 && id!=second && BindingKey.Window(id)==hwnd,"unique opaque binding per open");
        Check(BindingKey.Window(BindingKey.Create((nint)0x7fff4444))==0x7fff4444,"HWND round-trip");
        foreach(var bad in new string?[]{null,"",new string('0',32),id[1..],id+"0",id[..31]+"g",id[..30]+"😀"})
            Reject(()=>BindingKey.Window(bad),"reject blank or malformed binding");
        BindingKey.Require(hwnd,id);
        BindingKey.Require(hwnd,id,hwnd);
        Reject(()=>BindingKey.Require(other,id),"foreign explicit window");
        Reject(()=>BindingKey.Require(hwnd,id,other),"foreign HWND file");
        Reject(()=>BindingKey.Require(hwnd,null,hwnd),"HWND file alone cannot authorize COM");
        var first=new WorkbookIdentity(hwnd,23,"A.xlsx",@"C:\A.xlsx",51,id);
        BindingKey.Validate(first,first,true);
        Reject(()=>BindingKey.RequireTurn(id,null,first.Stamp),"bound turn cannot run in an unbound client");
        Reject(()=>BindingKey.RequireTurn(id,second,first.Stamp),"old request cannot borrow another live binding");
        Reject(()=>BindingKey.RequireTurn(null,id,first.Stamp),"request omitted binding");
        Reject(()=>BindingKey.RequireTurn(id,id,null),"request omitted workbook identity");
        Reject(()=>BindingKey.Validate(first,first,false),"closed and reopened at same path, HWND, PID and name");
        foreach(var changed in new[] {first with {Window=other},first with {Pid=24},first with {Name="B.xlsx"},
            first with {FullName=@"D:\A.xlsx"},first with {Format=52},first with {BindingId=second},
            first with {BindingId=null}})
        {
            Reject(()=>BindingKey.Validate(first,changed,true),"identity field changed");
            Check(changed.Stamp!=first.Stamp,"recovery and reference keys include complete binding");
        }
        Check(first.Stamp.Length==64,"SHA-256 workbook identity");
        Console.WriteLine($"{count} workbook anchor checks passed.");
    }
}
