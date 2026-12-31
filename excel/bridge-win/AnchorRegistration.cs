using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;

namespace ExcelLive;

// No paths, sheet names, moniker IDs, process handles, cell data or proxy addresses.
internal sealed class AnchorDiagnostics(int attempt)
{
    public string ObjectType => nameof(IBindCtx);
    public string PayloadType => "Excel.Workbook";
    public string MonikerType => "ItemMoniker";
    public int Flags => 1; // ROTFLAGS_REGISTRATIONKEEPSALIVE, never ALLOWANYCLIENT
    public string Stage { get; set; } = "verify";
    public string Hresult { get; set; } = "0x00000000";
    public int Attempt => attempt;
    public bool Readback { get; set; }
    public bool IdentityMatched { get; set; }
    public bool? Revoked { get; set; }
    public string? CleanupHresult { get; set; }

    internal void Fail(Exception error) => Hresult = $"0x{error.GetBaseException().HResult:X8}";
    internal string Description => Stage switch
    {
        "lookup" or "create_context" or "store" => "无法准备工作簿身份信息",
        "register" => "注册工作簿身份失败",
        "readback" => "无法读回工作簿身份",
        "identity" or "verify" => "工作簿身份校验失败",
        "probe" => "独立桥接进程未能验证工作簿",
        _ => "未能确认工作簿连接"
    };
}

// A Workbook belongs to EXCEL.EXE. Registering that proxy directly requires
// table marshaling of a foreign proxy (E_INVALIDARG, KB 148374). The native
// bind context lives in this process. Keep that local object in the ROT and
// return its Workbook parameter via ordinary COM marshaling to each client.
internal sealed class AnchorRegistration(
    IRunningObjectTable table, IMoniker moniker, IBindCtx holder, string id, AnchorDiagnostics trace)
    : IDisposable
{
    int? cookie;
    bool stored,disposed;
    static string Key(string id) => "ExcelLiveSidecar.Workbook."+id;

    internal static object Resolve(IRunningObjectTable table, IMoniker moniker, string id, Func<object?,object?> keep)
    {
        int hr=table.GetObject(moniker,out object? entry);
        keep(entry);
        if(hr<0) throw new COMException(BindingKey.Lost,hr);
        if(hr!=0 || entry is not IBindCtx context) throw new InvalidOperationException(BindingKey.Lost);
        context.GetObjectParam(Key(id),out object? workbook);
        keep(workbook);
        return workbook ?? throw new InvalidOperationException(BindingKey.Lost);
    }

    internal void Publish(object book, Func<object?,object?> keep, Func<object,object,bool> same)
    {
        if(stored || disposed) throw new InvalidOperationException("绑定已使用。");
        trace.Stage="store";
        holder.RegisterObjectParam(Key(id),book);
        stored=true;
        trace.Stage="register";
        cookie=table.Register(trace.Flags,holder,moniker);
        trace.Stage="readback";
        var roundTrip=Resolve(table,moniker,id,keep);
        trace.Readback=true;
        trace.Stage="identity";
        trace.IdentityMatched=same(roundTrip,book);
        if(!trace.IdentityMatched) throw new InvalidOperationException(BindingKey.Lost);
    }

    public void Dispose()
    {
        if(disposed) return;
        disposed=true;
        // Never obscure the original HRESULT. Dropping the parameter limits
        // the lifetime of references held by a stale client even on ROT errors.
        if(cookie.HasValue)
        {
            try { table.Revoke(cookie.Value); trace.Revoked=true; }
            catch(Exception e) when(e is not OutOfMemoryException)
            {
                trace.Revoked=false;
                trace.CleanupHresult=$"0x{e.HResult:X8}";
            }
        }
        if(stored)
        {
            try
            {
                int hr=holder.RevokeObjectParam(Key(id));
                if(hr!=0) trace.CleanupHresult ??= $"0x{hr:X8}";
            }
            catch(Exception e) when(e is not OutOfMemoryException)
            { trace.CleanupHresult ??= $"0x{e.HResult:X8}"; }
        }
    }
}

// One reader owns stdin. Ignore commands before a recoverable failure or
// while an attempt is running. Only an explicit retry can resume that owner.
internal sealed class AnchorRetry
{
    int state;
    internal void Arm() => Interlocked.Exchange(ref state,1);
    internal void Command(string? line)
    {
        if(line=="retry") Interlocked.CompareExchange(ref state,2,1);
    }
    internal bool Take() => Interlocked.CompareExchange(ref state,0,2)==2;
}
