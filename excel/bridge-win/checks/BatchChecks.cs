using ExcelLive;
using System.Text.Json;
using System.Runtime.InteropServices;

internal static class BatchChecks
{
    public static void Run()
    {
        int count = 0;
        void Check(bool ok,string message)
        {
            if (!ok) throw new Exception(message);
            count++;
        }
        void Reject(Action act,string message)
        {
            try { act(); }
            catch (ArgumentException) { count++; return; }
            throw new Exception(message);
        }
        Tool ToolFor(string name) => Tool.All.Single(t=>t.Name==name);
        JsonElement Input(string json) => JsonSerializer.Deserialize<JsonElement>(json);
        JsonElement Args(object input) => JsonSerializer.SerializeToElement(input);
        var write = ToolFor("batch_write");
        var format = ToolFor("batch_format");
        var chart = ToolFor("create_chart");
        var verify = ToolFor("verify_report");
        var modify = ToolFor("modify_chart");
        var batch = Input("""
            {"sheet":"周报","blocks":[
              {"start_cell":"A1","values":[["周次","支付额","退款额","净成交额","退款率"]]},
              {"start_cell":"A2","values":[["W09"]]},
              {"start_cell":"B2","is_formula":true,"values":[["=SUMIFS(Raw!$K$2:$K$145,Raw!$C$2:$C$145,$A2)","=SUMIF('Raw'!$C:$C,A2,'Raw'!$L:$L)","=B2-C2","=IFERROR(C2/B2,0)"]]}
            ]}
            """);
        write.Validate(batch);
        Check(BatchRules.Validate(batch,true).SetEquals(["Raw"]),"resolved local reference set");
        Check(Operation.Describe(write,batch) is { Risk:"write", Mutating:true, Range:"A1:E2", Sheet:"周报" },"batch journal shape");
        var style = Input("""
            {"sheet":"周报","formats":[
              {"range":"A1:E1","bg_color_hex":"#223366","font_bold":true},
              {"range":"B2:D13","number_format":"$#,##0.00"},
              {"range":"E2:E13","number_format":"0.00%","highlight_above":0.2,"highlight_color":"#FFEFEF"},
              {"range":"A1:E13","autofit":"columns"}
            ]}
            """);
        format.Validate(style);
        Check(Operation.Describe(format,style) is { Risk:"write", Range:"A1:E13" },"style journal shape");
        var report = Input("""{"sheet":"周报","range":"A1:E13","chart_name":"净额趋势","expected_series":["净成交额"],"formula_columns":["支付额","退款额","净成交额","退款率"]}""");
        verify.Validate(report);
        Check(Operation.Describe(verify,report) is { Risk:"read",Mutating:false },"report read only");
        var goodChart = """
            {"source_sheet":"周报","source_range":"A1:E13","dest_sheet":"周报","dest_range":"G2:Q20",
            "chart_name":"净额趋势","title":"净成交额","chart_type":"line","series_names":["净成交额"],
            "line_width":1.5,"series_colors":["#2452A1"],"legend":"none","axis_format":"$#,##0","axis_title":"美元","gridlines":false}
            """;
        chart.Validate(Input(goodChart));
        modify.Validate(Input("""{"sheet":"周报","chart_name":"净额趋势","series_index":1,"series_name":"净成交额","line_width":1.5}"""));
        Reject(()=>modify.Validate(Input("""{"sheet":"周报","chart_name":"趋势","title":" =HYPERLINK(A1)"}""")),"chart titles must be literal");
        var escaped = Cells.Input(Args(new[]{new[]{"  =1","\t+2","@SUM(A1)","-123","text"}}),false);
        Check(escaped[0,0] as string == "'  =1" && escaped[0,1] as string == "'\t+2" && escaped[0,2] as string == "'@SUM(A1)" &&
            escaped[0,3] as string == "'-123" && escaped[0,4] as string == "text","guard literal strings");
        Reject(()=>modify.Validate(Input("""{"sheet":"周报","chart_name":"趋势","series_index":1,"line_width":1.5}""")),"modify requires series name");
        Reject(()=>chart.Validate(Input(goodChart.Replace("1.5","-0.5"))),"negative width");
        Reject(()=>chart.Validate(Input(goodChart.Replace("line\"","column\""))),"column width");
        Reject(()=>chart.Validate(Input(goodChart.Replace("#2452A1","blue"))),"non hex color");
        Reject(()=>chart.Validate(Input(goodChart.Replace("\"#2452A1\"","\"#2452A1\",\"#fff123\""))),"extra colors");
        Reject(()=>chart.Validate(Input(goodChart.Replace("[\"净成交额\"]","[\"净成交额\",\"净成交额\"]"))),"repeated series");
        Reject(()=>verify.Validate(Input("""{"sheet":"R","range":"A1:F999"}""")),"large report");
        Reject(()=>verify.Validate(Input("""{"sheet":"R","range":"A1:F9","expected_series":["Net"]}""")),"unnamed chart");
        var headers = new object?[]{"周次","支付额","退款额","净成交额","退款率"};
        Check(ChartRules.Columns(1,headers,["净成交额"]).SequenceEqual([4]),"only net");
        Check(ChartRules.Columns(3,headers,["退款率","支付额"]).SequenceEqual([7,4]),"selected order");
        Check(ChartRules.Columns(1,headers,null).SequenceEqual([2,3,4,5]),"legacy default");
        Reject(()=>ChartRules.Columns(1,headers,["净额"]),"no fuzzy header match");
        Reject(()=>ChartRules.Columns(1,["A","Net","NET"],["net"]),"ambiguous source");
        ChartRules.Source("A1:E13",null,"pie",1);
        bool Matches(string f) => ChartRules.Bound(f,"Live.xlsx","周报",new(1,1),new(13,5),4,1);
        Check(Matches("=SERIES('周报'!$D$1,周报!$A$2:$A$13,'[Live.xlsx]周报'!$D$2:$D$13,1)"),"local SERIES");
        Check(!Matches("=SERIES(周报!D1,周报!A2:A13,周报!C2:C13,1)"),"wrong source");
        Check(!Matches("=SERIES(周报!B1,周报!A2:A13,周报!D2:D13,1)"),"wrong header");
        Check(!Matches("=SERIES(周报!D1,周报!A2:A13,[Other]周报!D2:D13,1)"),"wrong book");
        Check(!Matches("=SERIES(周报!D1,周报!A2:A13,周报!D2:D13,2)"),"wrong index");
        Check(ChartRules.Bound("=SERIES('Bob''s Q1'!D1,'Bob''s Q1'!A2,'Bob''s Q1'!D2,1)","x.xlsx","Bob's Q1",new(1,1),new(2,5),4,1),"single point and apostrophe");
        foreach (string bad in new[]{
            """{"sheet":"R","blocks":[]}""",
            """{"sheet":"R","blocks":[{"start_cell":"XFD1","values":[[0,1]]}]}""",
            """{"sheet":"R","blocks":[{"start_cell":"B1","values":[[1,2]]},{"start_cell":"C1","values":[[0]]}]}""",
            """{"sheet":"R","blocks":[{"start_cell":"A1","sheet":"Raw","values":[[1]]}]}""",
            """{"sheet":"R","blocks":[{"start_cell":"A1","start_cell":"B1","values":[[1]]}]}""",
            """{"sheet":"R","blocks":[{"start_cell":"A1","is_formula":true,"values":[[1]]}]}""",
            """{"sheet":"R","blocks":[{"start_cell":"A1","is_formula":true,"values":[["=INDIRECT(A1)"]]}]}"""
        }) Reject(()=>write.Validate(Input(bad)), "bad write accepted "+bad);
        foreach (string bad in new[]{
            """{"sheet":"R","formats":[{"range":"A1:E10001","font_bold":true}]}""",
            """{"sheet":"R","formats":[{"range":"A1","highlight_above":0.2}]}""",
            """{"sheet":"R","formats":[{"range":"A1","highlight_color":"#112233"}]}""",
            """{"sheet":"R","formats":[{"range":"A1","highlight_above":"=1","highlight_color":"#112233"}]}""",
            """{"sheet":"R","formats":[{"range":"A1","number_format":"=1+2"}]}"""
        }) Reject(()=>format.Validate(Input(bad)), "bad format accepted "+bad);
        Reject(()=>write.Validate(Args(new{ sheet="R", blocks=Enumerable.Repeat(new {start_cell="A1",values=new[]{ new[]{1} }},33) })),"item count");
        Reject(()=>write.Validate(Args(new{ sheet="R", blocks=new[]{new { start_cell="A1",values=new[]{ new int[10001] }}} })),"total cells");
        foreach (var ok in new[] {"=1","=IF(B2>0,C2/B2,0)","=ROUND(SUM('Q3 销售'!D2:D200),2)","=SUMIF(Raw!$C$2:$C$145,$A2,Raw!$K$2:$K$145)","=IFERROR((D1-E1)/D1,0)","=TEXT(B2,\"W00\")","=1.2E-3","=IF($A2=\"\",\"\",$A2)","=SUM(明细!$D:$D)","=SUM('Bob''s Q1'!$D:$D)"})
            BatchRules.Formula(ok,[]);
        foreach (var bad in new[] {"1","=WEBSERVICE(A1)","=HYPERLINK(\"x\")","=IMAGE(A1)","=INDIRECT(\"[x]Raw!A1\")","=EXEC(\"x\")","=RTD(A1)","=CALL(A1)","=XLM.NAME(A1)","=Risky(A1)","=SUM('[x]Raw'!A1)","='cmd|test'!A1","=A1(B1)","=SUM('Raw'!A1","='Q1:Q3'!A1","=DDE(1)","=TRUE(1)","=SUM(A1)\n"})
            Reject(()=>BatchRules.Formula(bad,[]),"unsafe formula "+bad);
        Check(DiagnosisGuard.Parse("""{"path":"copy.xlsx","excelPid":123}""").ExcelPid == 123,"retry identity");
        Reject(()=>DiagnosisGuard.Parse("""{"path":"copy.xlsx","excelPid":0}"""),"retry requires positive process");
        var failure = DiagnosisFailure.From("对象清单","Raw",new InvalidOperationException("problem",new COMException("missing",unchecked((int)0x800A03EC))));
        Check(failure is { Sheet:"Raw",Item:"对象清单",Code:"0x800A03EC",Reason:"problem" },"structured failures");
        Console.WriteLine($"{count} batch, chart, formula and diagnosis checks passed.");
    }
}
