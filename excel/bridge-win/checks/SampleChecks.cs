using ExcelLive;
using System.Text.Json;

internal static class SampleChecks
{
    internal static void Run()
    {
        int n=0;
        void Check(bool ok,string label)
        {
            if(!ok) throw new Exception("Sample failure: "+label);
            n++;
        }
        void Reject(Action action,string label)
        {
            try { action(); }
            catch(Exception e) when (e is StyleUnavailable or ArgumentException or JsonException)
            { n++; return; }
            throw new Exception("Expected rejection: "+label);
        }
        string AsJson(StyleResult result) => JsonSerializer.Serialize(result,Program.Json);
        var guard=StyleGuard.Parse("""{"workbook":"secret.xls","sheet":"W1","address":"B2:C4","objectName":""}""");
        Check(guard.Matches("secret.xls","W1","B2:C4",""),"range guard");
        Check(!guard.Matches("other.xls","W1","B2:C4",""),"new book");
        Check(!guard.Matches("secret.xls","W2","B2:C4",""),"new sheet");
        Check(!guard.Matches("secret.xls","W1","B2:C3",""),"new selection");
        Check(!guard.Matches("secret.xls","W1","","chart"),"new selection kind");
        var chartGuard=StyleGuard.Parse("""{"workbook":"secret.xls","sheet":"W1","address":"","objectName":"chart"}""");
        Check(chartGuard.Matches("secret.xls","W1","","chart"),"chart guard");
        Check(!chartGuard.Matches("secret.xls","W1","","chart2"),"new chart");
        Check(!chartGuard.Matches("secret.xls","W1","A1",""),"chart to cells");
        Reject(()=>StyleGuard.Parse("""{"workbook":"f","sheet":"w","address":"","objectName":""}"""),"no target");
        Reject(()=>StyleGuard.Parse("""{"workbook":"f","sheet":"w","address":"A2,A3","objectName":""}"""),"multi-area");
        Reject(()=>StyleGuard.Parse("""{"workbook":"f","sheet":"w","address":"A1"}"""),"incomplete guard");
        Reject(()=>StyleGuard.Parse("missing json"),"json");
        foreach(var w in new[]{"-1","0","+12","1888\n123","C:/File.xlsx","18446744073709551615"})
            Reject(()=>SampleStyle.Window(w),"unexpected window handle");
        Check(SampleStyle.Window("4000000000")==4000000000L,"unsigned window");
        Check(SampleStyle.ReadRgb(0x123456)=="#563412" && SampleStyle.ReadRgb(0x112233*1.0)=="#332211","OLE numbers");
        Check(SampleStyle.ReadRgb(-1)==null && SampleStyle.ReadRgb(4.5)==null && SampleStyle.ReadRgb(null)==null,"unknown colors");
        foreach(var label in new[]{"场次ID","订单号","会员编号","支付单量","观看UV","退款数","成交笔数","退款率","数量","units","Seller ID","Buyer count"})
            Check(SampleStyle.Number(new(label,true,"#,##0"))==null,"not amount "+label);
        foreach(var label in new[]{"支付额(USD)","金额","价格","客单价","单价","退款额（美元）","成交金额","净成交额","GMV","Paid Amount","Refund amount"})
            Check(SampleStyle.Number(new(label,true,"$#,##0.000;($#,##0.000)")) is ("amountDecimals",3),"money "+label);
        foreach(var fmt in new[]{"0.00000","0.##","#,###","0.00E+00","General","000000","0.0,","0.0%0","secret"})
            Check(SampleStyle.Number(new("金额",true,fmt))==null,"skip unknown format");
        foreach(var fmt in new[]{"yyyy-mm-dd","yyyy/mm/dd","yyyy-mm"})
            Check(SampleStyle.Number(new("开播日期",true,fmt)) is ("dateFormat",string date) && date==fmt,"date");
        Check(SampleStyle.Number(new("支付额",false,"0.00"))==null,"text values");
        Check(SampleStyle.Number(new("退款率",true,"0.0000%")) is ("percentDecimals",4),"percent");
        Check(SampleStyle.Number(new("退款率",true,"0%")) is ("percentDecimals",0),"percent no digits");
        Check(!SampleStyle.HasHeader([new("Alice",false,null),new("Bob",false,null)],false),"raw names");
        Check(!SampleStyle.HasHeader([new("支付额",true,"0.00"),new("支付额",true,"0.00")],false),"ambiguous labels");
        var head=new StyleFace("微软雅黑",11,true,"#325C6B","#FFFFFF");
        var body=new StyleFace("Aptos",10);
        var result=SampleStyle.Range(6,[new("secret",false,null),new("开播日期",true,"yyyy-mm-dd"),
            new("场次ID",true,"0"),new("支付额",true,"#,##0.00"),new("退款率",true,"0.0%")],
            [head,head,body],[body,body],false,true);
        Check(result.Suggested.Count==10 && result.Sampled==30 && result.Warnings.Length==1,"range result");
        Check(result.Suggested["amountDecimals"] is 2 && result.Suggested["headerBold"] is true,"unambiguous style");
        var ambiguous=SampleStyle.Range(2,[new("GMV",true,"0.00"),new("退款额",true,"0")],
            [head,body],[body],false,false);
        Check(!ambiguous.Suggested.ContainsKey("amountDecimals") && !ambiguous.Suggested.ContainsKey("headerColor"),"conflicting formats");
        var chart=SampleStyle.Chart([new("净成交额","#112233"),new("支付额","#314159"),new("secret","#246801"),new("退款额","#345678")],false);
        Check(chart.Suggested["primaryColor"] is "#314159" && chart.Suggested["refundColor"] is "#345678"
            && chart.Suggested["netColor"] is "#112233","chart semantics");
        Check(!AsJson(chart).Contains("secret") && !AsJson(result).Contains("secret"),"labels stay local");
        var wire=JsonSerializer.Deserialize<JsonElement>(AsJson(chart));
        Check(wire.GetProperty("ok").GetBoolean() && wire.GetProperty("kind").GetString()=="chart"
            && wire.GetProperty("cols").GetInt32()==4 && wire.GetProperty("suggested").EnumerateObject().Count()==3,"wire output");
        var fallback=SampleStyle.Chart([new("unknown","#8899FF"),new("unknown2","#AAAAAA")],false);
        Check(fallback.Suggested.Count==1 && fallback.Warnings.Length>0 && fallback.Suggested["primaryColor"] is "#8899FF","warned fallback");
        Reject(()=>SampleStyle.Chart([new("secret",null)],false),"unreadable chart color");
        Reject(()=>SampleStyle.Chart([new("退款额","#000000"),new("退款金额","#111111")],false),"conflicting chart");
        Reject(()=>SampleStyle.Chart(new StyleSeries[13],false),"series cap");
        Reject(()=>SampleStyle.Range(7,[new("支付额",true,"0.00")],[head],[body],false,false),"row cap");
        Reject(()=>SampleStyle.Range(5,new StyleColumn[17],[head],[body],true,false),"column cap");
        Reject(()=>SampleStyle.Range(3,[new("ID",true,"0")],[new("secret\npath",150)],[new("<invalid>",1)],false,false),"unsafe font names and sizes");
        Console.WriteLine($"{n} read-only style sample checks passed.");
    }
}
