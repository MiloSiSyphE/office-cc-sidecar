using System.Globalization;
using System.Text.Json;

namespace ExcelLive;
internal sealed partial class ExcelComClient
{
    sealed class BoardPalette
    {
        public string Navy="#142F4E",Pay="#305AC6",Net="#087C79",Alert="#B84919";
        public string? Font;
        public double Heading=14,Weight=1.75;
    }
    BoardPalette DashboardStyle(JsonElement[] references,List<string> notes)
    {
        var palette=new BoardPalette();
        foreach(var source in references)
        {
            using var lease=scope.Batch();
            var sheet=Sheet(source.GetProperty("sheet").GetString()!);
            var obj=source.TryGetProperty("object",out var o)?o:default;
            var kind=BoundReference.Text(obj,"kind");
            if(kind is "chart" or "pivotChart")
            {
                var chart=NamedChart(sheet,obj.GetProperty("name").GetString()!).Object("Chart");
                var series=chart.Object("SeriesCollection");
                for(int i=1;i<=Math.Min(3,series.Int("Count"));i++){
                    var item=series.Item(i);
                    var part=VisualRules.SeriesLayer(item.Int("ChartType"));
                    if(part==null)continue;
                    var layer=item.Object("Format").Object(part);
                    if(DrawingColor(layer) is not string color)continue;
                    if(part=="Line")palette.Weight=Math.Clamp(Measure(layer.Get("Weight")),1,3);
                    string name=item.Text("Name");
                    if(name.Contains("退款")||item.Int("AxisGroup")==2)palette.Alert=color;
                    else if(name.Contains("净")||part=="Line")palette.Net=color;
                    else palette.Pay=color;
                }
            }else if(BoundReference.Text(source,"address") is string addr && addr.Length>0){
                var first=BoundReference.Bounds(addr).Item1;
                var sample=sheet.Range(first.ToString());
                var fill=sample.Object("Interior");
                if(fill.Int("ColorIndex")!=-4142){
                    int c=fill.Int("Color");
                    if(DashboardReport.Contrast("#FFFFFF",Cells.HexColor(c))>=4.5)
                        palette.Navy=Cells.HexColor(c);
                    else notes.Add("参考表头底色偏浅，保留深底以确保白字可读。");
                }
                var font=sample.Object("Font");
                string face=font.Text("Name");
                if(!string.IsNullOrWhiteSpace(face)&&face.Length<=31)palette.Font=face;
                palette.Heading=Math.Clamp(Measure(font.Get("Size"))+2,12,18);
            }else notes.Add("未从此类对象提取风格，已保留默认样式。");
        }
        return palette;
    }
    static string DashboardSignature(Com tab,string address)
    {
        var (a,b)=Cell.Rectangle(address);
        var area=tab.Range(address);
        object?[][] Read(string property)=>Cells.Matrix(area.Get(property),b.Row-a.Row+1,b.Col-a.Col+1);
        return JsonSerializer.Serialize(new{formulas=Read("Formula"),values=Read("Value2")});
    }
    static void Paint(Com sheet,string range,string? fill=null,string? ink=null,double? size=null,bool bold=false)
    {
        var target=sheet.Range(range);
        if(fill!=null)target.Object("Interior").Set("Color",Cells.OleColor(fill));
        if(ink==null&&size==null&&!bold)return;
        var font=target.Object("Font");
        if(ink!=null)font.Set("Color",Cells.OleColor(ink));
        if(size.HasValue)font.Set("Size",size.Value);
        if(bold)font.Set("Bold",true);
    }
    static void DashboardSize(Com sheet,Com calc){
        var all=sheet.Range(DashboardPlan.Canvas);
        all.Set("RowHeight",17.5);
        all.Set("ColumnWidth",12.5);
        all.Set("VerticalAlignment",-4108);
        foreach(var (col,w) in new[]{("A",15),("B",16),("C",14),("E",17),("I",16),("M",17),("N",18),("P",13)})
            sheet.Range(col+"1").Set("ColumnWidth",w);
        foreach(var (area,h) in new[]{("A1:P1",32),("A2:P2",7),("A3:P3",27),("A4:P4",7),
            ("A5:P5",21),("A6:P6",32),("A9:P9",21),("A23:P23",6),("A24:P24",23),("A32:P32",7)})
            sheet.Range(area).Set("RowHeight",h);
        calc.Range(DashboardPlan.Helper).Set("ColumnWidth",16);
    }

    static void Stripe(Com tab,string area,BoardPalette p)
    {
        var (a,b)=Cell.Rectangle(area);
        Paint(tab,$"{a}:{new Cell(a.Row,b.Col)}","#DFE9F7",p.Navy,10,true);
        for(int r=a.Row+2;r<=b.Row;r+=2)
            Paint(tab,$"{new Cell(r,a.Col)}:{new Cell(r,b.Col)}","#F1F5FB");
    }
    static void Mark(Com sheet,string range,string expression){
        var rule=sheet.Range(range).Object("FormatConditions").Object("Add",2,Type.Missing,expression);
        rule.Object("Font").Set("Color",Cells.OleColor("#9F3618"));
        rule.Object("Interior").Set("Color",Cells.OleColor("#FFE3D4"));
    }
    static void Recolor(Com frame,BoardPalette p){
        var chart=frame.Object("Chart");
        var all=chart.Object("SeriesCollection");
        for(int i=1;i<=all.Int("Count");i++){
            var series=all.Item(i);
            if(VisualRules.SeriesLayer(series.Int("ChartType")) is not string layer)continue;
            var item=series.Object("Format").Object(layer);
            var name=series.Text("Name");
            var color=series.Int("AxisGroup")==2||name.Contains("退款")?p.Alert:
                name.Contains("净")||layer=="Line"?p.Net:p.Pay;
            DrawColor(item,Cells.OleColor(color),layer=="Fill");
            if(layer=="Line")item.Set("Weight",(float)p.Weight);
        }
        if(chart.Get("HasTitle") is true){
            var font=chart.Object("ChartTitle").Object("Font");
            font.Set("Size",12);font.Set("Bold",true);font.Set("Color",Cells.OleColor(p.Navy));
        }
    }

    void PolishNew(Com tab,Com calc,BoardPalette p,Action guard,List<string> issues)
    {
        guard();
        Paint(tab,DashboardPlan.Canvas,"#FFFFFF",p.Navy,10);
        if(p.Font!=null)tab.Range(DashboardPlan.Canvas).Object("Font").Set("Name",p.Font);
        Paint(tab,"A1:P1",p.Navy,"#FFFFFF",p.Heading,true);
        Paint(tab,"A3:P3","#F0F4FA","#445E79",10);
        foreach(string cell in new[]{"B3","E3","H3","K3","N3","P3"}){
            Paint(tab,cell,"#FFF0BD",p.Navy,11,true);tab.Range(cell).Set("HorizontalAlignment",-4108);
        }
        foreach(var (a,b,fill,ink,format,delta) in new[]{
            ("A","D","#EBF1FE",p.Pay,"#,##0","+#,##0;-#,##0;0"),
            ("E","H","#E3F4F2",p.Net,"#,##0","+#,##0;-#,##0;0"),
            ("I","L","#FFF0E6",p.Alert,"0.00%","+0.00\" pp\";-0.00\" pp\";0.00\" pp\""),
            ("M","P","#EDF1F6",p.Navy,"#,##0","+#,##0;-#,##0;0")
        }){
            guard();
            Paint(tab,$"{a}5:{b}9",fill,DashboardReport.LegibleInk(ink,fill));
            for(int r=5;r<=9;r++){
                var row=tab.Range($"{a}{r}:{b}{r}");
                row.Set("HorizontalAlignment",7); // center across selection, never merge
                var font=row.Object("Font");font.Set("Size",r==6?17:r==5?11:10);
                font.Set("Bold",r is 5 or 6);
            }
            tab.Range(a+"6").Set("NumberFormat",format);
            tab.Range(a+"7").Set("NumberFormat","\"基期   \""+format);
            tab.Range(a+"8").Set("NumberFormat",string.Join(";",delta.Split(';').Select(f=>"\"变化   \""+f)));
        }
        tab.Range("M9").Set("NumberFormat","0\" 位卖家超线\"");
        Paint(tab,"A24:P24",p.Navy,"#FFFFFF",11,true);
        Stripe(tab,"A25:G31",p);Stripe(tab,"H25:K28",p);
        Paint(tab,"M26:P29","#F1F5FB",p.Navy,10);
        Paint(tab,"H31:K31","#E3F4F2",p.Net,10,true);
        foreach(var span in new[]{"B26:E31","I26:K28","I31"})tab.Range(span).Set("NumberFormat","#,##0");
        tab.Range("D26:D31").Set("NumberFormat","+#,##0;-#,##0;0");
        tab.Range("F26:F31").Set("NumberFormat","0.00%");
        tab.Range("N26:N29").Set("NumberFormat","+#,##0.00######;-#,##0.00######;\"核对通过\"");
        Mark(tab,"N26:N29","=N26<>0");Mark(tab,"F26:G31","=$F26>$P$3");Mark(tab,"I9:L9","=$I$6>$P$3");
        Paint(tab,"A33:P34","#FFFFFF","#526880",9);
        guard();
        Paint(calc,DashboardPlan.Helper,"#FFFFFF",p.Navy,10);
        if(p.Font!=null)calc.Range(DashboardPlan.Helper).Object("Font").Set("Name",p.Font);
        Stripe(calc,"A1:I13",p);Stripe(calc,"A16:F22",p);
        Paint(calc,"A1:I1",p.Navy,"#FFFFFF",11,true);Paint(calc,"A16:F16",p.Navy,"#FFFFFF",11,true);
        Paint(calc,"A25:A28","#E8EFFD",p.Navy,10,true);
        calc.Range("A1:I1").Set("RowHeight",22);
        calc.Range("A16:F16").Set("RowHeight",22);
        calc.Range("F2:G13").Set("NumberFormat","#,##0");
        Mark(calc,"I2:I13","=$I2=\"预警\"");
        calc.Range("B2:D13").Set("NumberFormat","#,##0.00");
        calc.Range("E2:E13").Set("NumberFormat","0.00%");
        calc.Range("B17:E22").Set("NumberFormat","#,##0.00");
        foreach(var n in new[]{"DashPayRefund","DashTrend"}){
            guard();
            var frame=NamedChart(tab,n);
            var before=SeriesSignature(frame);
            Recolor(frame,p);
            if(SeriesSignature(frame)!=before) throw new InvalidOperationException(n+" 样式处理前后的图源不一致。");
        }
        if(tab.Range("A1").Object("Interior").Int("Color")!=Cells.OleColor(p.Navy)||
           tab.Range("B3").Object("Interior").Int("Color")!=Cells.OleColor("#FFF0BD"))
            issues.Add("标题或输入格样式与预期不符。");
    }

    static (double X,double Y,double R,double B) Box(Com o)
    {
        double left=Measure(o.Get("Left")),top=Measure(o.Get("Top"));
        return (left,top,left+Measure(o.Get("Width")),top+Measure(o.Get("Height")));
    }
    static bool Inside(Com shape,Com canvas){
        var outer=Box(canvas);var inner=Box(shape);
        return inner.X>=outer.X-0.5 && inner.Y>=outer.Y-0.5 && inner.R<=outer.R+0.5 && inner.B<=outer.B+0.5;
    }
    static string SeriesSignature(Com frame){
        var all=frame.Object("Chart").Object("SeriesCollection");
        return JsonSerializer.Serialize(Enumerable.Range(1,all.Int("Count")).Select(i=>{
            var s=all.Item(i);return new{formula=s.Text("Formula"),count=s.Object("Points").Int("Count"),group=s.Int("AxisGroup"),type=s.Int("ChartType")};
        }));
    }
    void InspectDashboard(Com tab,string range,List<string> notes)
    {
        var canvas=tab.Range(range);var objects=tab.Object("Shapes");
        var rects=new List<(double X,double Y,double R,double B)>();
        for(int i=1;i<=objects.Int("Count");i++){
            using var lease=scope.Batch();
            var item=objects.Item(i);var current=Box(item);var outer=Box(canvas);
            if(current.X>=outer.R || current.R<=outer.X || current.Y>=outer.B || current.B<=outer.Y)continue;
            if(!Inside(item,canvas))notes.Add(item.Text("Name")+" 超出打印范围。");
            if(rects.Any(r=>r.X<current.R-1 && r.R>current.X+1 && r.Y<current.B-1 && r.B>current.Y+1))
                notes.Add(item.Text("Name")+" 与其他图形边界重叠。");
            rects.Add(current);
        }
        var charts=tab.Object("ChartObjects");
        for(int c=1;c<=charts.Int("Count");c++){
            using var lease=scope.Batch();
            var frame=charts.Item(c);
            if(!Inside(frame,canvas))continue;
            var chart=frame.Object("Chart");var series=chart.Object("SeriesCollection");
            for(int i=1;i<=series.Int("Count");i++){
                var s=series.Item(i);
                if(VisualRules.SeriesLayer(s.Int("ChartType"))==null)continue;
                var axis=chart.Object("Axes",2,s.Int("AxisGroup"));
                if(s.Get("Values") is Array values && values.Cast<object?>().OfType<double>()
                    .Any(v=>v<Measure(axis.Get("MinimumScale"))-1e-8||v>Measure(axis.Get("MaximumScale"))+1e-8))
                    notes.Add(frame.Text("Name")+" 纵轴范围可能截断数据。");
            }
        }
        // Search rendered text without reading every cell through COM.
        var (first,last)=Cell.Rectangle(range);
        var raw=canvas.Get("Value2");int inspected=0;
        for(int r=first.Row;r<=last.Row;r++)for(int c=first.Col;c<=last.Col;c++){
            if(Cells.At(raw,r-first.Row,c-first.Col)==null)continue;
            if(++inspected>500){notes.Add("仅检查了前 500 个非空单元格的数值溢出。");return;}
            using var lease=scope.Batch();
            string a=new Cell(r,c).ToString();var rendered=tab.Range(a).Text("Text");
            if(rendered.StartsWith("###"))notes.Add(a+" 的数值显示被截断。");
        }
    }
    object PolishExisting(Com tab,BoardPalette p,Action guard,List<string> notes)
    {
        string area=Arg("range");
        var canvas=tab.Range(area);
        if(canvas.Get("MergeCells") is not false)throw new ArgumentException("已有合并单元格，请分区选择完整的未合并区域。");
        var before=DashboardSignature(tab,area);
        var charts=tab.Object("ChartObjects");
        var changed=new List<string>();
        var chartInfo=new List<object>();
        var sample=new List<string>();
        var amountRanges=new List<string>();
        bool live=IsLiveDashboard(tab,area);
        if(live){
            sample.AddRange(["A1","B3","A6","E6","I6","M6","A25","N26","A33"]);
            amountRanges.AddRange(["A6","E6"]);
        }
        foreach(var key in new[]{"title","metrics","details","alerts","amounts"}){
            if(Opt(key) is not string zone)continue;
            guard();
            if(key=="amounts")amountRanges.Add(zone);
            else sample.Add(Cell.Rectangle(zone).Start.ToString());
            switch(key){
                case "title":
                    Paint(tab,zone,p.Navy,"#FFFFFF",p.Heading,true);
                    if(p.Font!=null)tab.Range(zone).Object("Font").Set("Name",p.Font);
                    break;
                case "metrics":Paint(tab,zone,"#E8EFFD",p.Navy,12,true);break;
                case "details":Stripe(tab,zone,p);break;
                case "alerts":Paint(tab,zone,"#FFF0E6",DashboardReport.LegibleInk(p.Alert,"#FFF0E6"),10,true);break;
                case "amounts":tab.Range(zone).Set("NumberFormat","#,##0");break;
            }
            changed.Add(key+" "+zone);
        }
        for(int i=1;i<=charts.Int("Count");i++){
            using var lease=scope.Batch();guard();
            var frame=charts.Item(i);
            if(!Inside(frame,canvas))continue;
            var prior=SeriesSignature(frame);Recolor(frame,p);
            if(prior!=SeriesSignature(frame))throw new InvalidOperationException("图表绑定或系列类型发生变化，请回退本轮。");
            changed.Add(frame.Text("Name"));
            if(chartInfo.Count<8)chartInfo.Add(DescribeChart(frame));
            else if(chartInfo.Count==8 && !notes.Contains("仅返回前 8 张图的系列明细。"))notes.Add("仅返回前 8 张图的系列明细。");
        }
        guard();
        var printSetup=Page(tab,area,notes);
        var contrast=ReadContrast(tab,sample,notes);
        var balances=live?ReadBalances(tab,notes):null;
        var amountFormats=ReadAmountFormats(tab,amountRanges,notes);
        InspectDashboard(tab,area,notes);
        if(before!=DashboardSignature(tab,area))throw new InvalidOperationException("美化前后公式或数值不一致，请检查并回退本轮。");
        return new {ok=true,status=notes.Count==0?"complete":"partial",workbook=Workbook,sheet=Arg("sheet"),range=area,changed,
            printSetup,contrast,balances,amountFormats,charts=chartInfo,warnings=notes,valuesAndFormulasPreserved=true,
            review="仅检查当前状态、数值溢出和对象边界，未截图或切换筛选。"};
    }
}
