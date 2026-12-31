using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Globalization;
using System.Xml;
using System.Xml.Linq;

// Read *workbook cells*, never the chart's cached numeric series. A failing read
// must not fall back to ChartData, Excel activation or an external resource.
internal static partial class ChartPackage
{
    internal sealed record Series(int index,string name,int chartType,int axisGroup,string formula);
    internal sealed record Data(int id,string name,string kind,int? sourceId,string sheet,string range,
        object?[][] rows,Series[] series,bool embedded=true,string reader="pptx-xlsx");
    static readonly XNamespace P="http://schemas.openxmlformats.org/presentationml/2006/main",
        R="http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        C="http://schemas.openxmlformats.org/drawingml/2006/chart",
        S="http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    static InvalidDataException Invalid(string s)=>new("图表数据读取已停止。"+s);
    static string Required(string? value)=>!string.IsNullOrWhiteSpace(value)?value:throw Invalid("缺失内部引用。");
    static string Id(XElement? n)=>Required((string?)n?.Attribute(R+"id"));

    sealed class Package
    {
        readonly ZipArchive zip;
        readonly Dictionary<string,XElement> cache=new();
        public Package(ZipArchive archive){zip=archive;}
        public ZipArchiveEntry Part(string name){
            var part=zip.GetEntry(name)??throw Invalid("缺少内部文件 "+name);
            if(part.Length>64*1024*1024)throw Invalid("单个内嵌文件超过 64 MiB。");
            return part;
        }
        public XElement Xml(string name){
            if(cache.TryGetValue(name,out var found))return found;
            using var stream=Part(name).Open();
            using var reader=XmlReader.Create(stream,new XmlReaderSettings{XmlResolver=null,DtdProcessing=DtdProcessing.Prohibit,MaxCharactersInDocument=32*1024*1024});
            return cache[name]=XElement.Load(reader,LoadOptions.PreserveWhitespace);
        }
        public string Link(string from,string? id,string kind){
            int slash=from.LastIndexOf('/')+1;
            var rels=Xml(from[..slash]+"_rels/"+from[slash..]+".rels");
            var rel=rels.Elements().SingleOrDefault(e=>(id==null||(string?)e.Attribute("Id")==id)
               && ((string?)e.Attribute("Type"))?.EndsWith("/"+kind,StringComparison.Ordinal)==true)
               ??throw Invalid("仅支持本文件内的标准 "+kind+" 引用。");
            var raw=Required((string?)rel.Attribute("Target"));
            if(((string?)rel.Attribute("TargetMode")??"Internal")!="Internal" || raw.StartsWith("//") || raw.IndexOfAny([':', '\\', '#', '?'])>=0)
                throw Invalid("不跟随外部链接。");
            // Resolve OPC package URIs in memory. Never extract a referenced path to disk.
            var names=new List<string>();
            foreach(var item in (raw.StartsWith('/')?raw:from[..slash]+raw).Split('/')){
                if(item is "" or ".")continue;
                if(item==".."){
                    if(names.Count==0)throw Invalid("无效的包内相对路径。");
                    names.RemoveAt(names.Count-1);
                }else names.Add(item);
            }
            string path=string.Join("/",names);
            return zip.GetEntry(path)!=null?path:Uri.UnescapeDataString(path);
        }
        public string? OptionalPart(string from,string kind){
            if(zip.GetEntry(RelPath(from))==null)return null;
            return Optional(from,kind);
        }
        public string? Optional(string from,string kind){
            int slash=from.LastIndexOf('/')+1;
            var rels=Xml(from[..slash]+"_rels/"+from[slash..]+".rels");
            return rels.Elements().Any(x=>((string?)x.Attribute("Type"))?.EndsWith("/"+kind,StringComparison.Ordinal)==true)
                ?Link(from,null,kind):null;
        }
    }

    static string Text(XElement? node)=>node==null?"":string.Concat(node.Descendants(S+"t").Where(t=>t.Parent?.Name==S+"r"||t.Parent==node).Select(x=>x.Value));
    static object?[][] Cells(Package book,string worksheet,string? dictionary,int h,int w){
        var strings=dictionary==null?[]:book.Xml(dictionary).Elements(S+"si").Select(Text).ToArray();
        var rows=Enumerable.Range(0,h).Select(_=>new object?[w]).ToArray();
        var data=book.Xml(worksheet).Element(S+"sheetData")??throw Invalid("找不到工作表数据。");
        foreach(var c in data.Elements(S+"row").Elements(S+"c")){
            var address=(string?)c.Attribute("r")??"";
            int sep=0,col=0;
            while(sep<address.Length && address[sep] is >= 'A' and <= 'Z' && sep<3)col=col*26+address[sep++]-'A'+1;
            if(!int.TryParse(address.AsSpan(sep),out int row)||col<1||row<1||col>w||row>h)continue;
            rows[row-1][col-1]=DecodeCell(c,strings,address);
        }
        return rows;
    }
    static object? DecodeCell(XElement c,string[] strings,string address){
            var v=c.Element(S+"v")?.Value;
            if(v==null && c.Element(S+"f")!=null)throw Invalid("公式尚未计算。请在 Excel 中重算后关闭数据窗口。");
            return (string?)c.Attribute("t") switch{
                "s"=>int.TryParse(v,out int n)&&(uint)n<strings.Length?strings[n]:throw Invalid("共享字符串索引无效。"),
                "inlineStr"=>Text(c.Element(S+"is")),
                "b"=>v is "1" or "true",
                "str" or "d"=>v,
                "e"=>throw Invalid($"单元格 {address} 有 Excel 错误。"),
                _=>string.IsNullOrEmpty(v)?null:double.TryParse(v,NumberStyles.Float,CultureInfo.InvariantCulture,out var x)&&double.IsFinite(x)?x:throw Invalid($"单元格 {address} 的数值无效。")
            };
    }
    static (string,int) TypeOf(XElement plot){
        if(plot.Name==C+"barChart"){
            bool bar=(string?)plot.Element(C+"barDir")?.Attribute("val")=="bar";
            bool stack=(string?)plot.Element(C+"grouping")?.Attribute("val")=="stacked";
            return bar?(stack?("stackedBar",58):("bar",57)):(stack?("stacked",52):("column",51));
        }
        return plot.Name.LocalName switch{
            "lineChart"=>("line",4),"areaChart"=>("area",1),"pieChart"=>("pie",5),
            "doughnutChart"=>("doughnut",-4120),"scatterChart"=>("scatter",-4169),_=>throw Invalid("非标准图表，请使用 Office 编辑数据。")
        };
    }
    static string F(XElement ser,string key)=>Required(ser.Element(C+key)?.Descendants(C+"f").FirstOrDefault()?.Value);
    static string FindSlide(Package ppt,int slideId){
        const string main="ppt/presentation.xml";
        var page=ppt.Xml(main).Element(P+"sldIdLst")?.Elements(P+"sldId").SingleOrDefault(x=>(int?)x.Attribute("id")==slideId);
        return ppt.Link(main,Id(page),"slide");
    }
    static (string Slide,XElement Frame) FindFrame(Package ppt,int slideId,int shapeId){
        var slidePath=FindSlide(ppt,slideId);
        var frame=ppt.Xml(slidePath).Descendants(P+"graphicFrame").SingleOrDefault(x=>
            (int?)x.Element(P+"nvGraphicFramePr")?.Element(P+"cNvPr")?.Attribute("id")==shapeId)??throw Invalid("找不到目标对象，请核对幻灯片和对象编号。");
        return (slidePath,frame);
    }
    public static Data Read(string path,int slideId,int shapeId,int? sourceId=null){
        using var file=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete);
        using var zip=new ZipArchive(file,ZipArchiveMode.Read);
        var ppt=new Package(zip);
        var (slidePath,frame)=FindFrame(ppt,slideId,shapeId);
        var name=(string?)frame.Element(P+"nvGraphicFramePr")?.Element(P+"cNvPr")?.Attribute("name")??$"图表 {shapeId}";
        var tags=frame.Element(P+"nvGraphicFramePr")?.Descendants(P+"tags").FirstOrDefault();
        if(tags!=null){
            var tag=ppt.Xml(ppt.Link(slidePath,Id(tags),"tags")).Elements(P+"tag")
                .FirstOrDefault(t=>string.Equals((string?)t.Attribute("name"),"PPT_LIVE_XL_SOURCE",StringComparison.OrdinalIgnoreCase));
            if(int.TryParse((string?)tag?.Attribute("val"),out var sid))sourceId=sid;
        }
        string chartPath=ppt.Link(slidePath,Id(frame.Descendants(C+"chart").FirstOrDefault()),"chart");
        var chart=ppt.Xml(chartPath);
        string workbookPath=ppt.Link(chartPath,Id(chart.Element(C+"externalData")),"package");
        if(!workbookPath.EndsWith(".xlsx",StringComparison.OrdinalIgnoreCase))throw Invalid("仅支持嵌入的 .xlsx 工作簿。");
        using var buffer=new MemoryStream();
        using(var entry=ppt.Part(workbookPath).Open())entry.CopyTo(buffer);
        buffer.Position=0;
        using var inner=new ZipArchive(buffer,ZipArchiveMode.Read);
        var book=new Package(inner);
        const string wb="xl/workbook.xml";
        var tab=book.Xml(wb).Element(S+"sheets")?.Elements(S+"sheet").FirstOrDefault();
        string sheet=Required((string?)tab?.Attribute("name"));
        var sheetPath=book.Link(wb,Id(tab),"worksheet");
        var plots=chart.Descendants(C+"plotArea").FirstOrDefault()?.Elements().Where(p=>p.Elements(C+"ser").Any()).ToList();
        if(plots==null||plots.Count==0)throw Invalid("缺少图表系列。");
        string kind=plots.Select(p=>TypeOf(p).Item1).Distinct().Count()>1?"combo":TypeOf(plots[0]).Item1;
        var series=new List<(int order,int column,int type,int group,string formula)>();
        int height=0;
        var axes=plots[0].Elements(C+"axId").Select(x=>(string?)x.Attribute("val")).ToHashSet();
        foreach(var plot in plots){
            var (k,t)=TypeOf(plot);
            int group=plot.Elements(C+"axId").Any(x=>!axes.Contains((string?)x.Attribute("val")))?2:1;
            foreach(var ser in plot.Elements(C+"ser")){
                string header=F(ser,"tx"),cat=F(ser,k=="scatter"?"xVal":"cat"),values=F(ser,k=="scatter"?"yVal":"val");
                var m=Regex.Match(header,@"!\$?([A-Za-z]{1,3})\$?1$");
                if(!m.Success||!int.TryParse(Regex.Match(values,@"[0-9]+$").Value,out height))throw Invalid("只支持第一行表头、第一列分类的连续系列。");
                int col=m.Groups[1].Value.ToUpperInvariant().Aggregate(0,(a,c)=>a*26+c-'A'+1);
                int order=(int?)ser.Element(C+"order")?.Attribute("val")??series.Count;
                series.Add((order,col,t,group,$"=SERIES({header},{cat},{values},{order+1})"));
            }
        }
        int width=series.Count+1;
        ExcelGrid.CheckSize(height,width);
        if(!Charts.MatchesRegion(sheet,Path.GetFileName(workbookPath),height,width,series.Select(s=>s.formula).ToArray()))
            throw Invalid("系列未对应首张工作表从 A1 开始的连续区域。");
        var rows=Cells(book,sheetPath,book.Optional(wb,"sharedStrings"),height,width);
        var details=series.OrderBy(x=>x.order).Select((s,i)=>new Series(i+1,rows[0][s.column-1]?.ToString()??"",s.type,s.group,s.formula)).ToArray();
        return new(shapeId,name,kind,sourceId,sheet,ExcelGrid.Area(1,1,height,width),rows,details);
    }
}
