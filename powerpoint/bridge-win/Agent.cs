using System.Diagnostics;
using System.IO.Pipes;
using System.Text;
using System.Text.Json.Nodes;
using J = System.Text.Json.Nodes.JsonObject;

internal static class Agent
{
    public sealed record Input(string folder,string ask,string context,string prefs,bool allow);
    public static string? Find(){
        string home=Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
        var dirs=(Environment.GetEnvironmentVariable("PATH")??"").Split(Path.PathSeparator)
          .Append(Path.Combine(home,".local","bin")).Append(Path.Combine(home,"AppData","Roaming","npm"))
          .Where(p=>!string.IsNullOrWhiteSpace(p)).Select(p=>p.Trim('"')).ToArray();
        var exe=dirs.Select(p=>Path.Combine(p,OperatingSystem.IsWindows()?"claude.exe":"claude")).FirstOrDefault(File.Exists);
        return exe??dirs.Select(p=>Path.Combine(p,"node_modules","@anthropic-ai","claude-code","cli.js")).FirstOrDefault(File.Exists);
    }
    static async Task Relay(NamedPipeServerStream server,Input input,Func<string,J,CancellationToken,Task<object>> dispatch,CancellationToken ct)
    {
        await server.WaitForConnectionAsync(ct);
        using var reader=new StreamReader(server,Encoding.UTF8,false,4096,true);
        using var writer=new StreamWriter(server,new UTF8Encoding(false),4096,true){AutoFlush=true};
        while(await reader.ReadLineAsync(ct) is string line){
            try{
                var request=JsonNode.Parse(line)!.AsObject();var op=request.S("op");
                if(!Mcp.Ops.TryGetValue(op,out var spec)||(!input.allow && spec.write))throw new Exception("本轮只允许读取。请用户勾选「全工具」。");
                var result=await dispatch(op,request["args"]!.AsObject(),ct);
                await writer.WriteLineAsync(Wire.Dump(new{ok=true,result}));
            }catch(Exception e) when(!ct.IsCancellationRequested){await writer.WriteLineAsync(Wire.Dump(new{ok=false,error=e.Message}));}
        }
    }
    public static async Task<string> Run(Input input,Func<string,J,CancellationToken,Task<object>> dispatch,CancellationToken ct)
    {
        string path=Find()??throw new Exception("Claude Code 不可用");
        string rules=Path.Combine(AppContext.BaseDirectory,"AGENT_WORKFLOW_SPEC.md");
        if(!File.Exists(rules))throw new IOException("缺少 AGENT_WORKFLOW_SPEC.md，请重新完整解压。");
        string key="ppt-live-"+Guid.NewGuid().ToString("N");
        string config=Path.Combine(input.folder,key+".json");
        string bridge=Environment.ProcessPath!;
        var toolArgs=new List<string>();
        if(Path.GetFileNameWithoutExtension(bridge)=="dotnet")toolArgs.Add(Path.Combine(AppContext.BaseDirectory,"PowerPointComBridge.dll"));
        toolArgs.AddRange(["--mcp","--pipe",key]);
        var cfg=new {mcpServers=new{ppt_live=new{type="stdio",command=bridge,args=toolArgs}}};
        using var server=new NamedPipeServerStream(key,PipeDirection.InOut,1,PipeTransmissionMode.Byte,PipeOptions.Asynchronous|PipeOptions.CurrentUserOnly);
        using var session=CancellationTokenSource.CreateLinkedTokenSource(ct);
        var relay=Relay(server,input,dispatch,session.Token);
        try{
            await File.WriteAllTextAsync(config,Wire.Dump(cfg),ct);
            bool npm=path.EndsWith(".js");
            var psi=new ProcessStartInfo(npm?"node":path){WorkingDirectory=input.folder,RedirectStandardOutput=true,RedirectStandardInput=true,RedirectStandardError=true,UseShellExecute=false,CreateNoWindow=true,StandardInputEncoding=new UTF8Encoding(false),StandardOutputEncoding=Encoding.UTF8,StandardErrorEncoding=Encoding.UTF8};
            if(npm)psi.ArgumentList.Add(path);
            foreach(var arg in new[]{"-p","--output-format","stream-json","--verbose","--no-session-persistence","--permission-mode",input.allow?"bypassPermissions":"dontAsk","--mcp-config",config,"--append-system-prompt",File.ReadAllText(rules)})psi.ArgumentList.Add(arg);
            // Per-process only. Never edit the user's Claude settings.
            if(!input.allow){
                psi.ArgumentList.Add("--allowedTools");
                psi.ArgumentList.Add("mcp__ppt_live__*");
                psi.ArgumentList.Add("--strict-mcp-config");
                psi.ArgumentList.Add("--tools");
                psi.ArgumentList.Add("");
            }
            using var p=Process.Start(psi)??throw new Exception("无法启动 Claude Code。");
            using var stop=ct.Register(()=>{try{if(!p.HasExited)p.Kill(true);}catch{}});
            var errors=p.StandardError.ReadToEndAsync(ct);
            await p.StandardInput.WriteAsync(Wire.Dump(new{task=input.ask,access=input.allow?"edit working copy":"read only",preferences=input.prefs,context=JsonNode.Parse(input.context)}));
            p.StandardInput.Close();
            string result="";bool isError=false;int denied=0;
            while(await p.StandardOutput.ReadLineAsync(ct) is string line){
                J? msg;try{msg=JsonNode.Parse(line) as J;}catch{continue;}
                if(msg==null)continue;
                if(msg.S("type")=="result"){result=msg.S("result");isError=msg.B("is_error");denied=(msg["permission_denials"] as JsonArray)?.Count??0;}
                if(msg.S("type")=="assistant"&&msg["message"]?["content"] is JsonArray chunks){
                    foreach(var node in chunks.OfType<J>().Where(j=>j.S("type")=="text"))
                        Wire.Push("progress",new{text=node.S("text")});
                }
            }
            await p.WaitForExitAsync(ct);var stderr=await errors;
            ct.ThrowIfCancellationRequested();
            if(p.ExitCode!=0||isError||string.IsNullOrWhiteSpace(result)){
                string err=string.IsNullOrWhiteSpace(result)?stderr:result;
                throw new Exception("Claude Code 未完成。请检查登录与权限。"+err[..Math.Min(700,err.Length)]);
            }
            if(denied>0)result+=$"\n\nClaude Code 报告 {denied} 次工具调用未获授权，请核对本机权限策略与实际结果。";
            return result;
        }finally{
            session.Cancel();
            try{await relay;}catch(OperationCanceledException){}catch(IOException){}
            File.Delete(config);
        }
    }
}
