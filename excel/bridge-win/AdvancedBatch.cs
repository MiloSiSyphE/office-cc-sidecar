using System.Security.Cryptography;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace ExcelLive;

internal sealed record AdvancedResult(int Index,string Action,string Target,string Status,string Detail);
internal sealed record AdvancedReport(bool Ok,AdvancedResult[] Steps,
    [property:JsonPropertyName("retry_token")] string? RetryToken,
    [property:JsonPropertyName("audit_path")] string AuditPath);

// No user-controlled paths. The root and turn folder have already passed
// the same local-drive, no-reparse checks as the restore-point journal.
internal sealed partial class TurnJournal
{
    internal FileStream OpenAdvancedState(string fingerprint)
    {
        if (CurrentFolder()!=folder || fingerprint.Length!=64 || !fingerprint.All(char.IsAsciiHexDigit)) throw UnsafePath();
        string path=Path.Combine(root,"advanced-"+fingerprint+".state");
        return new FileStream(path,Regular(path)?FileMode.Open:FileMode.CreateNew,FileAccess.ReadWrite,FileShare.None);
    }

    internal FileStream OpenAdvancedAudit()
    {
        if (CurrentFolder()!=folder) throw UnsafePath();
        return new FileStream(Path.Combine(folder,"advanced-"+Guid.NewGuid().ToString("N")+".jsonl"),
            FileMode.CreateNew,FileAccess.Write,FileShare.Read);
    }
}

internal static class AdvancedRun
{
    sealed record Progress(string Turn,int Next,string? Token,bool Pending);
    static void Save(FileStream file,Progress progress)
    {
        file.Position=0;
        file.SetLength(0);
        JsonSerializer.Serialize(file,progress);
        file.Flush(true);
    }

    // Persist the source text and ordered steps in the temporary turn folder.
    // The public execution log carries only its ordinary redacted event.
    internal static AdvancedReport Run(TurnJournal turn, WorkbookIdentity identity, JsonElement input,
        Func<AdvancedStep,string> run)
    {
        var steps=AdvancedSpec.Parse(input);
        string? script=input.TryGetProperty("restricted_ps",out var source)?source.GetString():null;
        string? token=input.TryGetProperty("retry_token",out var retry)?retry.GetString():null;
        string fingerprint=Convert.ToHexString(SHA256.HashData(JsonSerializer.SerializeToUtf8Bytes(
            new {identity.Stamp,steps,script})));
        string number=Path.GetFileName(turn.Folder);
        using var state=turn.OpenAdvancedState(fingerprint);
        if (state.Length>4096) throw new InvalidOperationException("批次记录无效，请先核对工作簿。");
        var prior=state.Length==0?null:JsonSerializer.Deserialize<Progress>(state)
            ?? throw new InvalidOperationException("批次记录损坏，请先核对工作簿。");
        if (prior?.Pending==true)
            throw new InvalidOperationException("上一批次异常中断，请先核对实际变更或回退，不自动重放。");
        if (token!=prior?.Token || (token!=null && (prior==null||prior.Next<0||prior.Next>=steps.Count)))
            throw new InvalidOperationException("请使用相同工作簿、相同批次和最近返回的 retry_token。不得重复已完成步骤。");
        if (prior?.Turn==number&&prior.Token==null)
            throw new InvalidOperationException("本轮已经完成同一批次，请回读结果。");
        int first=token==null?0:prior!.Next;
        using var audit=turn.OpenAdvancedAudit();
        void Log(object entry)
        {
            audit.Write(JsonSerializer.SerializeToUtf8Bytes(entry,Program.Json));
            audit.WriteByte((byte)'\n');
            audit.Flush(true);
        }
        Log(new {started=DateTimeOffset.UtcNow,workbookId=identity.Stamp,sheet=steps[0].Sheet,restricted_ps=script,
            firstPending=first+1,steps});
        Save(state,new(number,first,null,true));
        var results=new List<AdvancedResult>();
        int failed=-1;
        for (int i=0;i<steps.Count;i++)
        {
            var step=steps[i];
            string status,detail;
            if (i<first) {status="succeeded";detail="上次已完成，未再次执行。";}
            else if (failed>=0) {status="unexecuted";detail="前一步失败，本步尚未开始。";}
            else
            {
                Log(new {running=i+1,at=DateTimeOffset.UtcNow});
                try {detail=run(step);status="succeeded";}
                catch (Exception error) {
                    status="failed";
                    failed=i;
                    string msg=error.Message.Replace('\n',' ').Replace('\r',' ');
                    detail=$"{msg[..Math.Min(msg.Length,500)]} (0x{error.GetBaseException().HResult:X8})。本步可能部分生效，请回读后再重试或回退。";
                }
            }
            var result=new AdvancedResult(i+1,step.Action,step.Target,status,detail);
            results.Add(result);
            Log(result);
        }
        string? next=failed<0?null:Guid.NewGuid().ToString("N");
        Log(new {finished=DateTimeOffset.UtcNow,ok=failed<0,retry_token=next});
        Save(state,new(number,failed<0?steps.Count:failed,next,false));
        return new(failed<0,[..results],next,audit.Name);
    }
}

internal sealed partial class ExcelComClient
{
    object AdvancedBatch(nint root,string? expectedBook,TurnJournal? turn)
    {
        if (turn==null) throw new InvalidOperationException("请使用 Chat 的高级模式。此批次要求已绑定的工作簿及写入前快照。");
        var identity=Identity(root,expectedBook);
        TurnJournal.RequireBinding(turn.Folder,identity);
        var sheet=Sheet(Arg("sheet"));
        string name=sheet.Text("Name");
        if (!VisualSame(name,Arg("sheet"))) throw new InvalidOperationException("未找到指定工作表。");
        var result=AdvancedRun.Run(turn,identity,args,step=>{
            using var lease=scope.Batch();
            void Verify()
            {
                if (TurnJournal.Current()?.Folder!=turn.Folder || Identity(root,expectedBook)!=identity ||
                    sheet.Text("Name")!=name || Sheet(name).Text("Name")!=name)
                    throw new InvalidOperationException("当前会话、工作簿或工作表已切换。");
                TurnJournal.RequireBinding(turn.Folder,identity);
            }
            Verify();
            RecheckReferences(root,turn);
            string detail=AdvancedEdit(sheet,step);
            Verify();
            return detail;
        });
        // Use an MCP error result for partial application, so a failed batch
        // never appears as a successful journal entry or a completed turn.
        if (!result.Ok) throw new InvalidOperationException(JsonSerializer.Serialize(result,Program.Json));
        return result;
    }
}
