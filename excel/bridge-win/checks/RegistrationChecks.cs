using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using ExcelLive;

// Interface fakes exercise the production publish/readback/revoke path on
// non-Windows runners. Native marshaling is covered by anchor-rot-smoke.ps1.
internal static class RegistrationChecks
{
    sealed class Holder : IBindCtx
    {
        internal string? Key;
        internal object? Value;
        internal int Releases;
        internal bool Missing;
        public void RegisterObjectParam(string key,object proxy) { Key=key; Value=proxy; }
        public void GetObjectParam(string key,out object? value) => value=key==Key && !Missing ? Value : null;
        public int RevokeObjectParam(string key) { Releases++; if(key!=Key) return -1; Value=null; return 0; }
        public void EnumObjectParam(out IEnumString value)=>throw new NotSupportedException();
        public void RegisterObjectBound(object value)=>throw new NotSupportedException();
        public void RevokeObjectBound(object value)=>throw new NotSupportedException();
        public void ReleaseBoundObjects()=>throw new NotSupportedException();
        public void SetBindOptions(ref BIND_OPTS opts)=>throw new NotSupportedException();
        public void GetBindOptions(ref BIND_OPTS opts)=>throw new NotSupportedException();
        public void GetRunningObjectTable(out IRunningObjectTable table)=>throw new NotSupportedException();
    }
    sealed class Table : IRunningObjectTable
    {
        internal object? Entry;
        internal int Flags, Revocations;
        internal bool FailRegister, FailRevoke, WrongType;
        internal int MissingHr;
        public int Register(int flags,object entry,IMoniker key)
        {
            if(FailRegister || entry is not Holder)
                throw new ArgumentException("Value does not fall within the expected range.");
            Entry=entry;Flags=flags;
            return 4312;
        }
        public void Revoke(int cookie)
        {
            Revocations++;
            if(cookie!=4312 || FailRevoke) throw new COMException("disconnected",unchecked((int)0x80010108));
            Entry=null;
        }
        public int GetObject(IMoniker key,out object value)
        {
            value=WrongType ? new object() : Entry!;
            return MissingHr;
        }
        public int IsRunning(IMoniker key)=>Entry==null ? 1 : 0;
        public void NoteChangeTime(int cookie,ref FILETIME time)=>throw new NotSupportedException();
        public int GetTimeOfLastChange(IMoniker key,out FILETIME time)=>throw new NotSupportedException();
        public void EnumRunning(out IEnumMoniker result)=>throw new NotSupportedException();
    }

    internal static void Run()
    {
        int count=0;
        void Check(bool expected,string description)
        {
            if(!expected) throw new Exception(description);
            count++;
        }
        const string id="00000001445566778899aabbccddeeff";
        var book=new object();
        var table=new Table();
        try { table.Register(1,book,null!); throw new Exception("foreign proxy stored as ROT entry"); }
        catch(ArgumentException e){ Check(e.HResult==unchecked((int)0x80070057),"reported HRESULT"); }
        foreach(var mode in new[]{"ok","register","wrong-entry","missing","unavailable","identity","probe","revoke"})
        {
            var t=new Table {FailRegister=mode=="register",FailRevoke=mode=="revoke",WrongType=mode=="wrong-entry",
                MissingHr=mode=="unavailable" ? unchecked((int)0x800401E3) : 0};
            var h=new Holder {Missing=mode=="missing"};
            var trace=new AnchorDiagnostics(1);
            var registration=new AnchorRegistration(t,null!,h,id,trace);
            bool published=false;
            try
            {
                using(registration)
                {
                    registration.Publish(book,v=>v,(a,b)=>mode!="identity" && ReferenceEquals(a,b));
                    Check(t.Flags==1 && t.Entry==h && h.Value==book,"only the local holder may be registered");
                    Check(h.Key=="ExcelLiveSidecar.Workbook."+id,"per-binding key");
                    Check(AnchorRegistration.Resolve(t,null!,id,v=>v)==book,"independent resolution");
                    trace.Stage="probe";
                    if(mode=="probe") throw new TimeoutException();
                    published=true;
                }
            }
            catch(Exception e) when (e is ArgumentException or COMException or InvalidOperationException or TimeoutException)
            {
                trace.Fail(e);
            }
            registration.Dispose();
            Check(published==(mode is "ok" or "revoke"),"no commit before verification: "+mode);
            Check(h.Value==null && h.Releases==1,"drop parameter exactly once: "+mode);
            Check(t.Revocations==(mode=="register" ? 0 : 1),"release only own cookie: "+mode);
            Check(trace.Revoked==(mode=="register" ? null : (bool?)(mode!="revoke")),"report revoke: "+mode);
            Check(trace.Readback==(mode is "ok" or "identity" or "probe" or "revoke"),"readback state "+mode);
            Check(trace.IdentityMatched==(mode is "ok" or "probe" or "revoke"),"same COM identity "+mode);
            if(mode=="register") Check(trace.Stage=="register" && trace.Hresult=="0x80070057","retain ROT exception");
            if(mode=="unavailable") Check(trace.Stage=="readback" && trace.Hresult=="0x800401E3","native lookup HRESULT");
            if(mode=="revoke") Check(trace.CleanupHresult=="0x80010108" && trace.Hresult=="0x00000000","independent cleanup result");
            try { AnchorRegistration.Resolve(t,null!,id,v=>v); throw new Exception("stale key accepted"); }
            catch(Exception e) when(e is InvalidOperationException or COMException) { count++; }
        }
        var retry=new AnchorRetry();
        retry.Command("retry");
        Check(!retry.Take(),"reject command without a failure");
        retry.Arm();retry.Command("open");retry.Command(null);
        Check(!retry.Take(),"reject unrelated input");
        retry.Command("retry");retry.Command("retry");
        Check(retry.Take() && !retry.Take(),"one retry per error");
        retry.Arm();retry.Command("retry");
        Check(retry.Take(),"second failure can retry");
        Console.WriteLine($"{count} registration lifecycle checks passed.");
    }
}
