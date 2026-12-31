using J = System.Text.Json.Nodes.JsonObject;

// Fine-grained formatting must never require activating or rewriting ChartData.
internal static class ChartParts
{
    static readonly Dictionary<string,int> Titles=new(){["top"]=-4160,["left"]=-4131,["bottom"]=-4107,["right"]=-4152};
    static dynamic Chart(List<object> shapes){
        if(shapes.Count!=1||(int)((dynamic)shapes[0]).HasChart==0)throw new Exception("请选择一个原生图表。");
        return ((dynamic)shapes[0]).Chart;
    }
    static string Hex(int rgb)=>$"#{rgb&255:X2}{(rgb>>8)&255:X2}{(rgb>>16)&255:X2}";
    static bool IsLine(int type)=>type is 4 or 63 or 64 or 65 or 66 or 67 or -4169 or 72 or 73 or 74 or 75;
    static object Line(object item){
        dynamic line=((dynamic)item).Format.Line;
        int visibility=(int)line.Visible;
        return new{visibility,weight=(float)line.Weight,color=Hex((int)line.ForeColor.RGB)};
    }
    public static object Read(List<object> shapes){
        dynamic chart=Chart(shapes);
        int count=(int)chart.SeriesCollection().Count;
        var values=new List<object>();
        for(int index=1;index<=count;index++){
            dynamic s=chart.SeriesCollection(index);
            int type=s.ChartType;
            values.Add(new{index,name=(string)s.Name,type,axisGroup=(int)s.AxisGroup,line=IsLine(type)?Line((object)s):null});
        }
        return new{series=values};
    }
    internal static int SelectIndex(string[] names,J a,bool needsTarget){
        string name=a.S("seriesName");
        int index=a.I("seriesIndex");
        if(name.Length>0){
            var matches=Enumerable.Range(0,names.Length).Where(i=>string.Equals(names[i],name,StringComparison.OrdinalIgnoreCase)).ToArray();
            if(matches.Length!=1)throw new ArgumentException(matches.Length==0?"找不到指定系列。":"图表中有重名系列，请核对类别和系列序号后明确指定。");
            if(a["seriesIndex"]!=null&&index!=matches[0]+1)throw new ArgumentException("当前系列的位置与指定序号不一致。请重新检查图表。");
            index=matches[0]+1;
        }else if(a["seriesIndex"]==null){
            if(needsTarget&&names.Length!=1)throw new ArgumentException("图表包含多条系列，请先读回并指定系列名称或序号。");
            index=1;
        }
        if(index<1||index>names.Length)throw new ArgumentException($"系列序号应在 1 到 {names.Length} 之间。");
        return index;
    }
    public static object Apply(List<object> shapes,J a){
        dynamic chart=Chart(shapes);
        int count=(int)chart.SeriesCollection().Count;
        var names=new string[count];
        for(int i=0;i<count;i++)names[i]=(string)chart.SeriesCollection(i+1).Name;
        int point=a.I("pointIndex");
        bool needsTarget=new[]{"weight","color","labels","labelFormat","pointIndex"}.Any(a.ContainsKey);
        int index=SelectIndex(names,a,needsTarget);
        dynamic series=chart.SeriesCollection(index);
        if(point<0||point>0&&point>(int)series.Points().Count)throw new Exception("数据点序号超出范围。");
        dynamic item=point==0?series:series.Points(point);
        int type=(int)series.ChartType;
        bool isLine=IsLine(type);
        string pos=a.S("legendPosition");
        if(pos.Length>0&&!Titles.ContainsKey(pos))throw new Exception("图例位置无效。");
        if(a.F("weight",1) is <=0 or >50)throw new Exception("线宽须在 0 到 50 pt 之间。");
        if(a["color"]!=null){
            string value=a.S("color").TrimStart('#');
            if(value.Length!=6||!int.TryParse(value,System.Globalization.NumberStyles.HexNumber,null,out int c))throw new Exception("请输入 #RRGGBB 颜色。");
            int bgr=((c&255)<<16)|(c&65280)|(c>>16);
            if(isLine&&point==0){item.Format.Line.ForeColor.RGB=bgr;}
            else if(isLine){item.MarkerStyle=8;item.MarkerForegroundColor=bgr;item.MarkerBackgroundColor=bgr;}
            else{item.Format.Fill.Solid();item.Format.Fill.ForeColor.RGB=bgr;}
        }
        if(a["weight"]!=null){item.Format.Line.Weight=a.F("weight",1);}
        if(a["labels"]!=null){
            if(point>0)item.HasDataLabel=a.B("labels");else series.HasDataLabels=a.B("labels");
        }
        if(a.S("labelFormat").Length>0){
            if(point>0){item.HasDataLabel=true;item.DataLabel.NumberFormat=a.S("labelFormat");}
            else{series.HasDataLabels=true;series.DataLabels().NumberFormat=a.S("labelFormat");}
        }
        foreach(var (field,which,group) in new[]{("categoryTitle",1,1),("valueTitle",2,1),("secondaryTitle",2,2)}){
            if(a[field]==null)continue;
            dynamic axis=chart.Axes(which,group);
            bool enabled=a.S(field).Length>0;axis.HasTitle=enabled;if(enabled)axis.AxisTitle.Text=a.S(field);
        }
        if(pos.Length>0){chart.HasLegend=true;chart.Legend.Position=Titles[pos];}
        chart.Refresh();
        object? line=(isLine&&point==0)||a["weight"]!=null?Line((object)item):null;
        if(a["weight"]!=null&&Math.Abs(Wire.Obj(line!).F("weight",0)-a.F("weight",1))>0.01f)
            throw new IOException("线宽回读与请求不同。请核对图表后再继续。");
        return new {seriesIndex=index,pointIndex=point,seriesName=(string)series.Name,line};
    }
}
