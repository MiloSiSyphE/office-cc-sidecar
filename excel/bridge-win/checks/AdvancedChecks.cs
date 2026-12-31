using System.Text.Json;
using ExcelLive;

internal static class AdvancedChecks
{
    internal static void Run()
    {
        int count=0;
        void Check(bool ok,string label)
        {
            if (!ok) throw new Exception(label);
            count++;
        }
        void Reject(Action action,string label)
        {
            try { action(); }
            catch(Exception e) when(e is InvalidOperationException or ArgumentException)
            {count++;return;}
            throw new Exception(label);
        }
        JsonElement J(object item)=>JsonSerializer.SerializeToElement(item);
        var tool=Tool.All.Single(t=>t.Name=="advanced_batch");
        string sheet="直播看板";
        string[] weeks=Enumerable.Range(1,12).Select(i=>$"W{i:00}").ToArray();
        object[] controls=[
            new {action="list",range="B3",items=new[]{"全站","UK","US","DE"},expected="全站",value="UK"},
            new {action="list",range="E3",items=new[]{"全部","收藏卡","潮玩","腕表"},expected="全部",value="腕表"},
            new {action="list",range="H3",items=weeks,value="W09"},
            new {action="list",range="K3",items=weeks,value="W08"},
            new {action="list",range="N3",items=new[]{"净成交额","支付额","退款额","退款金额率","支付单量"},expected="净成交额",value="支付单量"},
            new {action="ratio",range="P3",value=0.10}
        ];
        var input=J(new{sheet,steps=controls});
        tool.Validate(input);
        var parsed=AdvancedSpec.Parse(input);
        Check(parsed.Count==6 && parsed[0].Expected as string=="全站" && parsed[4].Text=="支付单量" &&
            parsed[5].Number==0.10 && parsed.All(x=>x.Sheet==sheet),"six controls parsed without separate confirms");
        Check(tool.Mutates && tool.Fields.All(f=>f.Name!="confirm"),"snapshot required, no second authorization");
        Check(J(tool.InputSchema()).GetProperty("properties").GetProperty("steps").GetProperty("type").GetString()=="array","steps schema");
        object[] operations=[
            new {action="row_height",range="A2:F2",value=20.25},
            new {action="column_width",range="C1",value=17},
            new {action="one_page",range="A1:P32"},
            new {action="series_axis",chart="DashPayRefund",series="退款金额率",axis="secondary"},
            new {action="number_format",range="B5:B14",value="#,##0"},
            new {action="fill",range="B5:B14",value="#3A4F51"}
        ];
        tool.Validate(J(new {sheet,steps=operations}));
        var series=AdvancedSpec.Parse(J(new{sheet,steps=operations}))[3];
        Check(series.Chart=="DashPayRefund" && series.Range==null && series.Axis=="secondary","named chart axis");
        foreach (object bad in new object[]{
            new {action="list",range="A1",items=new[]{"=1","UK"}},
            new {action="list",range="A1",items=new[]{" UK","DE"}},
            new {action="list",range="A1",items=new[]{"UK","uk"}},
            new {action="list",range="A1",items=new[]{"UK,US","DE"}},
            new {action="list",range="A1",items=new[]{"UK","DE"},value="CA"},
            new {action="list",range="A1",items=new[]{"UK","DE"},expected="UK"},
            new {action="list",range="A1",items=new[]{"UK","DE"},expected="CA",value="UK"},
            new {action="list",range="A1:A2",items=weeks},
            new {action="ratio",range="A1",value=1.1},
            new {action="ratio",range="A1",expected=1.1,value=1.0},
            new {action="ratio",range="A1",sheet="elsewhere"},
            new {action="row_height",range="A1",value=500},
            new {action="column_width",range="A1",value=0},
            new {action="one_page",range="Raw!A1"},
            new {action="one_page",range="A1:Z9999"},
            new {action="series_axis",chart="chart",axis="primary"},
            new {action="series_axis",chart="chart",series="A",axis="unknown"},
            new {action="fill",range="A1",value="#123"},
            new {action="unknown",range="A1"}
        }) Reject(()=>tool.Validate(J(new {sheet,steps=new[]{bad}})),"invalid advanced step accepted");
        Reject(()=>tool.Validate(J(new {sheet,steps=controls,confirm=true})),"no second authorization field");
        Reject(()=>tool.Validate(J(new {sheet,steps=controls,retry_token="../1234"})),"no external retry paths");
        Reject(()=>tool.Validate(J(new {sheet,steps=new[]{controls[0],controls[0]}})),"overwriting duplicate input");
        Reject(()=>tool.Validate(J(new {sheet,steps=Enumerable.Repeat(controls[0],33)})),"too many steps");
        Reject(()=>tool.Validate(J(new {sheet,steps=Array.Empty<object>()})),"empty steps");
        Reject(()=>tool.Validate(J(new {sheet})),"no operation");
        Reject(()=>tool.Validate(J(new {sheet,steps=controls,restricted_ps="x"})),"two operation sources");
        string source="$sheet.Range('B2').RowHeight = 20.25\r\n$sheet.Range('C1:G1').ColumnWidth = 14";
        var script=J(new {sheet,restricted_ps=source});
        tool.Validate(script);
        var typed=AdvancedSpec.Parse(script);
        Check(typed.Count==2 && typed[0].Action=="row_height" && typed[0].Number==20.25 &&
            typed[1].Range=="C1:G1" && typed[1].Action=="column_width","lower declarative PowerShell syntax into typed steps");
        string axis="$sheet.ChartObjects('DashPayRefund').Chart.SeriesCollection('退款金额率').AxisGroup = 2";
        string page="$sheet.PageSetup.PrintArea = 'A1:P35'\n$sheet.PageSetup.Zoom = $false\n"+
            "$sheet.PageSetup.FitToPagesWide = 1\n$sheet.PageSetup.FitToPagesTall = 1";
        var scriptOps=AdvancedSpec.Parse(J(new {sheet,restricted_ps=source+"\n"+axis+"\n"+page}));
        Check(scriptOps.Count==4 && scriptOps[2]==series,"restricted chart and typed step have identical scope and arguments");
        Check(scriptOps[3]==new AdvancedStep(sheet,"one_page","A1:P35"),"full print block is one typed step");
        Check(AdvancedSpec.Parse(J(new {sheet,restricted_ps=axis[..^1]+"1"}))[0].Axis=="primary","restricted primary axis");
        foreach(string invalid in new[]{
            axis+"; Get-Process",axis+"\n"+axis,axis.Replace("2","3"),axis.Replace("$sheet","$book.ActiveSheet"),
            axis.Replace("SeriesCollection","FullSeriesCollection"),axis.Replace("退款金额率","退款' + '金额率"),
            page.Split('\n')[0],page.Replace("$false","$true"),page.Replace("$false","(0 -eq 1)"),
            page.Replace("A1:P35","Raw!A1:P35"),page+"\n"+page,page+"\n$sheet.Application.Quit()",
            page.Replace("FitToPagesWide = 1","FitToPagesWide = 2"),page.Replace("PrintArea","PrintTitleColumns")
        }) Reject(()=>tool.Validate(J(new {sheet,restricted_ps=invalid})),"invalid restricted chart or page setting");
        foreach (string invalid in new[]{
            "Get-Process","Invoke-WebRequest","Get-Content file.txt","$sheet.Application.Quit()",
            "$sheet.Range('B1').RowHeight = 1; echo x",
            "$sheet.Range('B2').RowHeight = (1 + 1)","$sheet.Range('C3').Value2 = 1",
            "$sheet.Range('C3').RowHeight = $n","$sheet.Range('A1').RowHeight = 20 | Out-File",
            "$sheet.Range('A1').ColumnWidth = 2\n$sheet.Range('A1').ColumnWidth = 5",
            "$sheet.Range('Raw!B3').ColumnWidth = 20", source+"\n#", source+"\r",source+"\0"
        }) Reject(()=>tool.Validate(J(new {sheet,restricted_ps=invalid})),"unsupported script accepted");
        foreach (string key in new[]{"ColumnWidth","RowHeight"})
        {
            Check(NativeRules.Arguments("Range","set",key,[20d]) is [20],"native "+key);
            Check(NativeRules.Arguments("Range","get",key,[]).Length==0,"read "+key);
        }
        Check(NativeRules.Step("Worksheet",J(new[]{"ChartObjects","DashPayRefund"})).Kind=="ChartObject","native chart lookup");
        Check(NativeRules.Step("ChartObject",J(new[]{"Chart"})).Kind=="Chart","native chart");
        Check(NativeRules.Arguments("Series","set","AxisGroup",[2d]) is [2],"native axis group");
        Check(NativeRules.Arguments("PageSetup","set","Zoom",[false]) is [false],"native zoom off");
        foreach (string key in new[]{"FitToPagesTall","FitToPagesWide"})
            Check(NativeRules.Arguments("PageSetup","set",key,[1d]) is [1],"one page "+key);

        var root=Directory.CreateTempSubdirectory("advanced-checks-");
        try
        {
            TurnJournal Start(int turn)
            {
                root.CreateSubdirectory(turn.ToString());
                File.WriteAllText(Path.Combine(root.FullName,"current.txt"),turn.ToString());
                return new TurnJournal(root.FullName);
            }
            var journal=Start(1);
            var identity=new WorkbookIdentity(71,159,"book.xlsx","book.xlsx",51);
            var other=identity with{Window=73};
            int saved=0;
            var calls=new List<string>();
            string Apply(AdvancedStep item){calls.Add(item.Target);return "ok";}
            var partial=(AdvancedReport)journal.Run(tool,input,identity,()=>identity,
                path=>{saved++;File.WriteAllText(path,"safe");},()=>AdvancedRun.Run(journal,identity,input,step=>{
                    if (step.Range=="H3") throw new InvalidOperationException("busy");
                    return Apply(step);
                }));
            Check(saved==1 && File.ReadAllText(Path.Combine(journal.Folder,"before.xlsx"))=="safe","snapshot before writes");
            Check(!partial.Ok && partial.RetryToken?.Length==32 && partial.Steps.Select(row=>row.Status).SequenceEqual(
                new[]{"succeeded","succeeded","failed","unexecuted","unexecuted","unexecuted"}),"precise failure boundaries");
            Check(calls.Count==2,"stop after failure");
            Check(File.ReadAllLines(partial.AuditPath).Length==11,"bounded step audit");
            Reject(()=>AdvancedRun.Run(journal,identity,input,Apply),"partial run cannot restart without a valid token");
            var retry=J(new {sheet,steps=controls,retry_token=partial.RetryToken});
            Reject(()=>AdvancedRun.Run(journal,other,retry,Apply),"retry cannot switch workbook identity");
            Reject(()=>AdvancedRun.Run(journal,identity,J(new {sheet,steps=operations,retry_token=partial.RetryToken}),Apply),"retry cannot change operations");
            var resumed=Start(2);
            var complete=AdvancedRun.Run(resumed,identity,retry,Apply);
            Check(complete.Ok && complete.RetryToken==null && calls.Count==6 &&
                calls.Distinct().Count()==6,"retry only previously failed or unexecuted steps, even across turns");
            Reject(()=>AdvancedRun.Run(resumed,identity,retry,Apply),"consumed retry token rejected");
            Reject(()=>AdvancedRun.Run(resumed,identity,input,Apply),"identical completed batch not replayed");
            Reject(()=>AdvancedRun.Run(journal,identity,script,Apply),"stale turn rejected");
            var logged=AdvancedRun.Run(resumed,identity,script,Apply);
            Check(JsonSerializer.Deserialize<JsonElement>(File.ReadLines(logged.AuditPath).First()).GetProperty("restricted_ps").GetString()==source,"exact script recorded");
            Check(!File.ReadAllText(Path.Combine(journal.Folder,"journal.jsonl")).Contains("UK"),"public journal does not contain input values");
        }
        finally {root.Delete(true);}
        Console.WriteLine($"{count} advanced validation, execution, retry, script and native capability checks passed.");
    }
}
