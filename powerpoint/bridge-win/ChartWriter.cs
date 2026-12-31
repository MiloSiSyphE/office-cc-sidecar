using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;
using System.Text.Json.Nodes;
using J=System.Text.Json.Nodes.JsonObject;

// All package writes target a fresh, unopened SaveCopyAs revision.
// No AddChart, embedded chart server, clipboard, or transient Excel workbook.
internal static partial class ChartPackage
{
    static readonly XNamespace D="http://schemas.openxmlformats.org/drawingml/2006/main",
        Rel="http://schemas.openxmlformats.org/package/2006/relationships",
        CT="http://schemas.openxmlformats.org/package/2006/content-types";
    const string OfficeMime="application/vnd.openxmlformats-officedocument.";
    static XAttribute At(string name,object value)=>new(name,value);
    static XElement Val(string name,object value)=>new(C+name,At("val",value));
    static string Str(object? v)=>Convert.ToString(v,CultureInfo.InvariantCulture)??"";
    static void Put(ZipArchive z,string path,XElement xml){
        if(z.Mode==ZipArchiveMode.Update)z.GetEntry(path)?.Delete();
        using var s=z.CreateEntry(path,CompressionLevel.Fastest).Open();xml.Save(s,SaveOptions.DisableFormatting);
    }
    static XElement Types()=>new(CT+"Types",
        new XElement(CT+"Default",At("Extension","rels"),At("ContentType","application/vnd.openxmlformats-package.relationships+xml")),
        new XElement(CT+"Default",At("Extension","xml"),At("ContentType","application/xml")));
    static XElement Mime(string path,string type)=>new(CT+"Override",At("PartName","/"+path),At("ContentType",OfficeMime+type));
    static XElement Link(string id,string kind,string target)=>new(Rel+"Relationship",At("Id",id),At("Type",R.NamespaceName+"/"+kind),At("Target",target));
    static string RelPath(string from){int i=from.LastIndexOf('/')+1;return from[..i]+"_rels/"+from[i..]+".rels";}
    internal static byte[] NewBook(ExcelGrid g,bool worksheet=false){
        using var mem=new MemoryStream();
        using(var z=new ZipArchive(mem,ZipArchiveMode.Create,true)){
            var types=Types();types.Add(Mime("xl/workbook.xml","spreadsheetml.sheet.main+xml"),Mime("xl/worksheets/sheet1.xml","spreadsheetml.worksheet+xml"));
            var styleIndices=new Dictionary<ExcelNumberFormat,int>();
            for(int r=worksheet?0:1;r<g.Rows;r++)
                for(int c=0;c<g.Cols;c++)
                    if(g.NumberFormat(r,c) is { } format&&format!=ExcelNumberFormat.General)
                        styleIndices.TryAdd(format,styleIndices.Count+1);
            if(styleIndices.Count>0)types.Add(Mime("xl/styles.xml","spreadsheetml.styles+xml"));
            Put(z,"[Content_Types].xml",types);
            Put(z,"_rels/.rels",new XElement(Rel+"Relationships",Link("rId1","officeDocument","xl/workbook.xml")));
            Put(z,"xl/workbook.xml",new XElement(S+"workbook",new XAttribute(XNamespace.Xmlns+"r",R.NamespaceName),
                new XElement(S+"sheets",new XElement(S+"sheet",At("name","Data"),At("sheetId",1),new XAttribute(R+"id","rId1")))));
            Put(z,"xl/_rels/workbook.xml.rels",new XElement(Rel+"Relationships",Link("rId1","worksheet","worksheets/sheet1.xml"),
                styleIndices.Count>0?Link("rId2","styles","styles.xml"):null));
            if(styleIndices.Count>0)Put(z,"xl/styles.xml",NewNumberStyles(styleIndices));
            var data=new XElement(S+"sheetData");
            for(int i=0;i<g.Rows;i++){
                var row=new XElement(S+"row",At("r",i+1));data.Add(row);
                for(int j=0;j<g.Cols;j++){
                    var cell=Cell(g,i,j,worksheet);
                    if((worksheet||i>0)&&g.NumberFormat(i,j) is { } format&&styleIndices.TryGetValue(format,out int index))
                        cell.Add(At("s",index));
                    row.Add(cell);
                }
            }
            Put(z,"xl/worksheets/sheet1.xml",new XElement(S+"worksheet",new XElement(S+"dimension",At("ref",g.Address)),data));
        }
        return mem.ToArray();
    }
    static XElement NewNumberStyles(Dictionary<ExcelNumberFormat,int> styleIndices){
        var styles=XElement.Parse("""
            <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
              <fonts count="1"><font/></fonts>
              <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
              <borders count="1"><border/></borders>
              <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
              <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
              <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
            </styleSheet>
            """);
        var xfs=styles.Element(S+"cellXfs")!;
        var custom=new Dictionary<string,int>(StringComparer.Ordinal);
        foreach(var (format,_) in styleIndices.OrderBy(p=>p.Value)){
            int id=format.id;
            if(format.code is string code){
                custom.TryAdd(code,164+custom.Count);
                id=custom[code];
            }
            xfs.Add(new XElement(S+"xf",At("numFmtId",id),At("fontId",0),At("fillId",0),
                At("borderId",0),At("xfId",0),At("applyNumberFormat",1)));
        }
        xfs.SetAttributeValue("count",1+styleIndices.Count);
        if(custom.Count>0)styles.AddFirst(new XElement(S+"numFmts",At("count",custom.Count),
            custom.Select(p=>new XElement(S+"numFmt",At("numFmtId",p.Value),At("formatCode",p.Key)))));
        return styles;
    }

    static XElement Cell(ExcelGrid grid,int row,int col,bool worksheet=false){
        var cell=new XElement(S+"c",At("r",ExcelGrid.Col(col+1)+(row+1)));
        object? v=grid.Cells[row,col];if(v==null)return cell;
        if(worksheet&&v is bool flag)cell.Add(At("t","b"),new XElement(S+"v",flag?1:0));
        else if(v is double && (worksheet||row>0))cell.Add(new XElement(S+"v",Str(v)));
        else cell.Add(At("t","inlineStr"),new XElement(S+"is",new XElement(S+"t",new XAttribute(XNamespace.Xml+"space","preserve"),Str(v))));
        return cell;
    }
    // Preserve unrelated cells, formulas, formatting and other parts of imported workbooks.
    static byte[] UpdateBook(byte[] original,ExcelGrid g,object?[][] old,J input,bool worksheet=false){
        using var mem=new MemoryStream();mem.Write(original);mem.Position=0;
        using(var z=new ZipArchive(mem,ZipArchiveMode.Update,true)){
            var book=new Package(z);const string wb="xl/workbook.xml";
            var tabs=book.Xml(wb).Element(S+"sheets")!.Elements(S+"sheet").ToArray();
            if(!worksheet&&tabs.Length!=1)throw Invalid("多工作表请用 PowerPoint 手工编辑。");
            string sheet=book.Link(wb,Id(tabs[0]),"worksheet");
            var xml=book.Xml(sheet);var data=xml.Element(S+"sheetData")!;
            bool resize=g.Rows!=old.Length||g.Cols!=old[0].Length;
            if(resize&&xml.Descendants(S+"tablePart").Any())throw Invalid("Excel 表格的自动扩展范围需要手工调整。");
            var entries=data.Elements(S+"row").ToDictionary(x=>(int)x.Attribute("r")!);
            var start=ExcelGrid.Start(input);bool patch=input["start"]!=null;
            var cells=patch?ExcelGrid.Parse(input):null;
            for(int i=0;i<Math.Max(g.Rows,old.Length);i++){
                if(patch&&(i<start.Row-1||i>=start.Row-1+cells!.Rows))continue;
                if(!entries.TryGetValue(i+1,out var row)){
                    row=new XElement(S+"row",At("r",i+1));
                    var next=data.Elements(S+"row").FirstOrDefault(x=>(int)x.Attribute("r")!>i+1);
                    if(next==null)data.Add(row);else next.AddBeforeSelf(row);
                }
                var found=row.Elements(S+"c").ToDictionary(x=>(string)x.Attribute("r")!);
                for(int j=0;j<Math.Max(g.Cols,old[0].Length);j++){
                    if(patch&&(j<start.Col-1||j>=start.Col-1+cells!.Cols))continue;
                    string addr=ExcelGrid.Col(j+1)+(i+1);
                    found.TryGetValue(addr,out var prev);
                    bool outside=i>=old.Length||j>=old[0].Length;
                    if(prev?.Element(S+"f")!=null || (outside&&prev!=null&&prev.HasElements))
                        throw Invalid("无法覆盖公式或图表以外的数据。请在 Excel 中检查 "+addr+"。");
                    if(i>=g.Rows||j>=g.Cols){if(!outside)prev?.Remove();continue;}
                    var cell=Cell(g,i,j,worksheet);
                    if(prev!=null){
                        if(prev.Attribute("s") is XAttribute style)cell.SetAttributeValue("s",style.Value);
                        prev.ReplaceWith(cell);
                    }else{
                        var next=row.Elements(S+"c").FirstOrDefault(c=>Column((string)c.Attribute("r")!)>j+1);
                        if(next==null)row.Add(cell);else next.AddBeforeSelf(cell);
                    }
                }
            }
            if(resize)xml.Element(S+"dimension")?.Remove();
            Put(z,sheet,xml);
        }
        return mem.ToArray();
    }
    static int Column(string address)=>address.TakeWhile(char.IsLetter).Aggregate(0,(n,c)=>26*n+c-'A'+1);

    static XElement Reference(ExcelGrid g,string sheet,string key,int col,bool numeric,bool header=false,string fmt="General"){
        int count=header?1:g.Rows-1;string type=numeric?"num":"str",let=ExcelGrid.Col(col+1);
        string addr="'"+sheet.Replace("'","''")+"'!$"+let+(header?"$1":"$2:$"+let+"$"+g.Rows);
        var cache=new XElement(C+(type+"Cache"),numeric?new XElement(C+"formatCode",fmt):null,Val("ptCount",count));
        for(int r=0;r<count;r++){
            var obj=g.Cells[header?0:r+1,col];if(obj!=null)cache.Add(new XElement(C+"pt",At("idx",r),new XElement(C+"v",Str(obj))));
        }
        return new XElement(C+key,new XElement(C+(type+"Ref"),new XElement(C+"f",addr),cache));
    }
    static XElement SeriesNode(ExcelGrid g,string sheet,int j,string type,string fmt,J opts){
        bool scatter=type=="scatter";
        var ser=new XElement(C+"ser",Val("idx",j-1),Val("order",j-1),Reference(g,sheet,"tx",j,false,true));
        if(opts["colors"] is JsonArray colors&&colors.Count>0){
            var color=colors[(j-1)%colors.Count]!.ToString().TrimStart('#').ToUpperInvariant();
            var fill=new XElement(D+"solidFill",new XElement(D+"srgbClr",At("val",color)));
            ser.Add(new XElement(C+"spPr",type=="line"?new XElement(D+"ln",fill):fill));
        }
        if(scatter)ser.Add(new XElement(C+"marker",Val("symbol","circle"),Val("size",6)));
        ser.Add(Reference(g,sheet,scatter?"xVal":"cat",0,scatter),Reference(g,sheet,scatter?"yVal":"val",j,true,false,fmt));
        if(type=="line")ser.Add(Val("smooth",0));
        return ser;
    }
    static XElement Axis(int id,int cross,bool value,bool horizontal,bool secondary,string fmt,J opts){
        var scaling=new XElement(C+"scaling",Val("orientation","minMax"));
        if(value)foreach(var key in new[]{"max","min"})if(opts[key]!=null)scaling.Add(Val(key,opts.S(key)));
        var axis=new XElement(C+(value?"valAx":"catAx"),Val("axId",id),scaling,Val("delete",secondary&&!value?1:0),
            Val("axPos",horizontal?(secondary?"t":"b"):(secondary?"r":"l")));
        if(value)axis.Add(new XElement(C+"numFmt",At("formatCode",fmt),At("sourceLinked",0)));
        axis.Add(Val("tickLblPos","nextTo"),Val("crossAx",cross),Val("crosses",secondary?"max":"autoZero"));
        return axis;
    }
    static XElement ChartXml(ExcelGrid g,string sheet,string kind,J opts,string rel){
        var chart=new XElement(C+"chart");
        if(opts.S("title").Length>0)chart.Add(new XElement(C+"title",new XElement(C+"tx",new XElement(C+"rich",new XElement(D+"bodyPr"),new XElement(D+"lstStyle"),
            new XElement(D+"p",new XElement(D+"r",new XElement(D+"t",opts.S("title")))))),Val("overlay",0)));
        else chart.Add(Val("autoTitleDeleted",1));
        var area=new XElement(C+"plotArea");chart.Add(area);
        int secondary=opts.I("secondary",kind=="combo"?g.Cols-1:0);
        var axes=new List<XElement>();
        for(int group=0;group<=(secondary>0?1:0);group++){
            string type=kind=="combo"?(group==1?"line":"column"):kind;
            bool bar=type is "column" or "bar" or "stacked" or "stackedBar",horizontal=type is "bar" or "stackedBar",
                stack=type is "stacked" or "stackedBar",pie=type is "pie" or "doughnut",scatter=type=="scatter";
            var series=Enumerable.Range(1,g.Cols-1).Where(c=>(c==secondary)==(group==1)).ToArray();
            string fmt=opts.S(group==0?"numberFormat":"secondaryFormat",series.All(g.Percent.Contains)?"0.0%":"General");
            var plot=new XElement(C+((bar?"bar":type)+"Chart"));
            if(bar)plot.Add(Val("barDir",horizontal?"bar":"col"),Val("grouping",stack?"stacked":"clustered"));
            if(type is "line" or "area")plot.Add(Val("grouping","standard"));
            if(scatter)plot.Add(Val("scatterStyle","marker"));
            plot.Add(Val("varyColors",pie?1:0));
            foreach(var j in series)plot.Add(SeriesNode(g,sheet,j,type,fmt,opts));
            if(opts.B("labels"))plot.Add(new XElement(C+"dLbls",Val("showVal",1)));
            if(bar){plot.Add(Val("gapWidth",opts.I("gapWidth",110)));if(stack)plot.Add(Val("overlap",100));}
            if(type=="doughnut")plot.Add(Val("holeSize",55));
            if(type=="line")plot.Add(Val("smooth",0));
            if(!pie){
                int x=100+group*2,y=x+1;plot.Add(Val("axId",x),Val("axId",y));
                axes.Add(Axis(x,y,scatter,!horizontal,group==1,"General",new J()));
                J scale=group==0?(J)opts.DeepClone():new();
                if(scale["min"]==null&&fmt.Contains('%')&&series.All(c=>
                    Enumerable.Range(1,g.Rows-1).All(r=>g.Cells[r,c] is not double value||value>=0)))
                    scale["min"]=0;
                axes.Add(Axis(y,x,true,horizontal,group==1,fmt,scale));
            }
            area.Add(plot);
        }
        area.Add(axes);
        if(opts.B("legend",g.Cols>2))chart.Add(new XElement(C+"legend",Val("legendPos","b"),Val("overlay",0)));
        chart.Add(Val("plotVisOnly",1),Val("dispBlanksAs","gap"));
        return new XElement(C+"chartSpace",new XAttribute(XNamespace.Xmlns+"c",C.NamespaceName),new XAttribute(XNamespace.Xmlns+"a",D.NamespaceName),
            new XAttribute(XNamespace.Xmlns+"r",R.NamespaceName),chart,new XElement(C+"externalData",new XAttribute(R+"id",rel),Val("autoUpdate",0)));
    }
    static XElement FrameNode(int id,string rel,float x,float y,float w,float h){
        static long Emu(float pt)=>(long)Math.Round(pt*12700);
        return new XElement(P+"graphicFrame",
            new XElement(P+"nvGraphicFramePr",new XElement(P+"cNvPr",At("id",id),At("name","Live Chart "+id)),new XElement(P+"cNvGraphicFramePr"),new XElement(P+"nvPr")),
            new XElement(P+"xfrm",new XElement(D+"off",At("x",Emu(x)),At("y",Emu(y))),new XElement(D+"ext",At("cx",Emu(w)),At("cy",Emu(h)))),
            new XElement(D+"graphic",new XElement(D+"graphicData",At("uri",C.NamespaceName),new XElement(C+"chart",new XAttribute(R+"id",rel)))));
    }
    static void RefreshRefs(XElement chart,ExcelGrid g,string sheet){
        foreach(var ser in chart.Descendants(C+"ser")){
            var header=F(ser,"tx");
            int j=Column(header[(header.LastIndexOf('!')+1)..].Replace("$","").ToUpperInvariant())-1;
            bool scatter=ser.Element(C+"xVal")!=null;
            string cat=scatter?"xVal":"cat",val=scatter?"yVal":"val";
            string fmt=ser.Element(C+val)?.Descendants(C+"formatCode").FirstOrDefault()?.Value??"General";
            ser.Element(C+"tx")!.ReplaceWith(Reference(g,sheet,"tx",j,false,true));
            ser.Element(C+cat)!.ReplaceWith(Reference(g,sheet,cat,0,scatter));
            ser.Element(C+val)!.ReplaceWith(Reference(g,sheet,val,j,true,false,fmt));
        }
    }
    public static Data Restyle(string path,int page,int id,J options){
        var old=Read(path,page,id);
        var opts=(J)options.DeepClone();
        string kind=opts.S("kind",old.kind);
        var grid=ExcelGrid.FromRows(old.rows);
        if(kind=="combo"&&opts["secondary"]==null){
            var secondary=old.series.FirstOrDefault(s=>s.axisGroup==2);
            if(secondary!=null)opts["secondary"]=secondary.index;
        }
        grid.ValidateChart(kind);
        Charts.ValidateStyle(opts,kind,grid.Cols-1);
        using(var file=File.Open(path,FileMode.Open,FileAccess.ReadWrite,FileShare.None))
        using(var zip=new ZipArchive(file,ZipArchiveMode.Update)){
            var ppt=new Package(zip);
            var (slidePath,frame)=FindFrame(ppt,page,id);
            string chartPath=ppt.Link(slidePath,Id(frame.Descendants(C+"chart").Single()),"chart");
            var root=ppt.Xml(chartPath);
            var chart=root.Element(C+"chart")!;
            var oldPlot=chart.Element(C+"plotArea")!;
            var oldSeries=oldPlot.Descendants(C+"ser").ToDictionary(s=>F(s,"tx"));
            if(opts["labels"]==null)opts["labels"]=oldPlot.Descendants(C+"showVal").Any(k=>new[]{"1","true"}.Contains((string?)k.Attribute("val")));
            CopyAxisFormat(oldPlot,opts);
            var generated=ChartXml(grid,old.sheet,kind,opts,Id(root.Element(C+"externalData"))).Element(C+"chart")!;
            var nextPlot=generated.Element(C+"plotArea")!;
            foreach(var newSeries in nextPlot.Descendants(C+"ser")){
                if(!oldSeries.TryGetValue(F(newSeries,"tx"),out var prior)){
                    // PowerPoint can normalize quoting on save. Match the stable order too.
                    int? order=(int?)newSeries.Element(C+"order")?.Attribute("val");
                    prior=oldSeries.Values.SingleOrDefault(s=>(int?)s.Element(C+"order")?.Attribute("val")==order);
                }
                if(prior==null||options.ContainsKey("colors")||newSeries.Element(C+"spPr")!=null)continue;
                if(prior.Element(C+"spPr") is XElement style)KeepSeriesColor(newSeries,style,kind==old.kind);
            }
            oldPlot.ReplaceWith(nextPlot);
            if(options.ContainsKey("title")){
                chart.Element(C+"title")?.Remove();
                chart.Element(C+"autoTitleDeleted")?.Remove();
                var title=generated.Element(C+"title")??generated.Element(C+"autoTitleDeleted");
                if(title!=null)chart.AddFirst(new XElement(title));
            }
            if(options.ContainsKey("legend")){
                var legend=chart.Element(C+"legend");
                if(!opts.B("legend"))legend?.Remove();
                else if(legend==null)nextPlot.AddAfterSelf(new XElement(generated.Element(C+"legend")!));
            }
            Put(zip,chartPath,root);
        }
        var result=Read(path,page,id);
        if(result.kind!=kind||result.sourceId!=old.sourceId||!result.rows.SelectMany(r=>r).SequenceEqual(old.rows.SelectMany(r=>r)))
            throw Invalid("换型后的图表数据或数据源与原图不一致。");
        return result;
    }
    static void CopyAxisFormat(XElement plot,J options){
        var axes=plot.Elements(C+"valAx").Where(ax=>(string?)ax.Element(C+"axPos")?.Attribute("val") is "l" or "r" or "t" or "b").ToArray();
        if(axes.Length==0)return;
        foreach(var (key,index) in new[]{("numberFormat",0),("secondaryFormat",1)}){
            if(options[key]!=null||index>=axes.Length)continue;
            if((string?)axes[index].Element(C+"numFmt")?.Attribute("formatCode") is string code)options[key]=code;
        }
    }
    static void KeepSeriesColor(XElement series,XElement original,bool sameType){
        if(sameType){
            series.Element(C+"tx")!.AddAfterSelf(new XElement(original));
            return;
        }
        bool line=series.Parent?.Name==C+"lineChart"||series.Parent?.Name==C+"scatterChart";
        var solid=original.Element(D+"solidFill")??original.Element(D+"ln")?.Element(D+"solidFill");
        if(solid!=null)series.Element(C+"tx")!.AddAfterSelf(new XElement(C+"spPr",line?new XElement(D+"ln",new XElement(solid)):new XElement(solid)));
    }
    public static Data Write(string path,int page,int id,int? source,ExcelGrid input,J opts,float x,float y,float w,float h){
        var old=id>0?Read(path,page,id):null;
        string kind=opts.S("kind",old?.kind??"column"),sheet=old?.sheet??"Data";
        var g=input;
        if(old!=null&&opts["start"]!=null){
            var start=ExcelGrid.Start(opts);
            g=ExcelGrid.Parse(new J{{"rows",JsonNode.Parse(Wire.Dump(old.rows))}}).Patch(input,start.Row,start.Col);
        }
        g.ValidateChart(kind);Charts.ValidateStyle(opts,kind,g.Cols-1);
        if(old!=null&&kind=="combo"&&opts["secondary"]==null){
            var other=old.series.FirstOrDefault(s=>s.axisGroup==2);
            if(other!=null&&other.index<g.Cols)opts["secondary"]=other.index;
        }
        using(var file=File.Open(path,FileMode.Open,FileAccess.ReadWrite,FileShare.None))
        using(var z=new ZipArchive(file,ZipArchiveMode.Update)){
            var ppt=new Package(z);
            const string main="ppt/presentation.xml";
            var slideRef=ppt.Xml(main).Element(P+"sldIdLst")!.Elements(P+"sldId").Single(s=>(int?)s.Attribute("id")==page);
            string sp=ppt.Link(main,Id(slideRef),"slide");
            var slide=ppt.Xml(sp);var tree=slide.Element(P+"cSld")!.Element(P+"spTree")!;
            var relations=ppt.Xml(RelPath(sp));var types=ppt.Xml("[Content_Types].xml");
            string NewId(){int n=1;while(relations.Elements().Any(e=>(string?)e.Attribute("Id")=="rId"+n))n++;return "rId"+n;}
            string Free(string prefix,string ext){int n=1;while(z.GetEntry(prefix+n+ext)!=null)n++;return prefix+n+ext;}
            string cp,bp;XElement chart,frame;byte[] data;
            if(old==null){
                id=checked(slide.Descendants(P+"cNvPr").Max(n=>(int)n.Attribute("id")!)+1);
                cp=Free("ppt/charts/chart",".xml");bp=Free("ppt/embeddings/Live",".xlsx");
                string rid=NewId();
                relations.Add(Link(rid,"chart","../charts/"+Path.GetFileName(cp)));
                types.Add(Mime(cp,"drawingml.chart+xml"),Mime(bp,"spreadsheetml.sheet"));
                Put(z,RelPath(cp),new XElement(Rel+"Relationships",Link("rId1","package","../embeddings/"+Path.GetFileName(bp))));
                chart=ChartXml(g,sheet,kind,opts,"rId1");data=NewBook(g);
                frame=FrameNode(id,rid,x,y,w,h);
                var ext=tree.Element(P+"extLst");if(ext==null)tree.Add(frame);else ext.AddBeforeSelf(frame);
            }else{
                frame=tree.Elements(P+"graphicFrame").Single(e=>(int?)e.Element(P+"nvGraphicFramePr")?.Element(P+"cNvPr")?.Attribute("id")==id);
                cp=ppt.Link(sp,Id(frame.Descendants(C+"chart").Single()),"chart");
                chart=ppt.Xml(cp);
                string rid=Id(chart.Element(C+"externalData"));
                bp=ppt.Link(cp,rid,"package");
                using var mem=new MemoryStream();using(var s=ppt.Part(bp).Open())s.CopyTo(mem);
                data=UpdateBook(mem.ToArray(),g,old.rows,opts);
                if(old.rows[0].Length==g.Cols&&kind==old.kind&&!new[]{"colors","title","labels","legend","min","max","gapWidth","numberFormat","secondaryFormat"}.Any(opts.ContainsKey))
                    RefreshRefs(chart,g,sheet);
                else{
                    var prior=chart.Element(C+"chart")!;
                    if(opts["title"]==null)opts["title"]=string.Concat(prior.Element(C+"title")?.Descendants(D+"t").Select(k=>k.Value)??[]);
                    if(opts["legend"]==null)opts["legend"]=prior.Element(C+"legend")!=null;
                    if(opts["labels"]==null)opts["labels"]=prior.Descendants(C+"showVal").Any(k=>new[]{"1","true"}.Contains((string?)k.Attribute("val")));
                    chart=ChartXml(g,sheet,kind,opts,rid);
                }
            }
            if(source is int sid){
                var nv=frame.Element(P+"nvGraphicFramePr")!.Element(P+"nvPr")!;
                var cust=nv.Element(P+"custDataLst");if(cust==null){cust=new XElement(P+"custDataLst");var ext=nv.Element(P+"extLst");if(ext==null)nv.Add(cust);else ext.AddBeforeSelf(cust);}
                var tagRef=cust.Element(P+"tags");string tp;XElement tags;
                if(tagRef==null){
                    tp=Free("ppt/tags/tag",".xml");string tr=NewId();
                    relations.Add(Link(tr,"tags","../tags/"+Path.GetFileName(tp)));
                    cust.Add(new XElement(P+"tags",new XAttribute(R+"id",tr)));
                    types.Add(Mime(tp,"presentationml.tags+xml"));tags=new XElement(P+"tagLst");
                }else{tp=ppt.Link(sp,Id(tagRef),"tags");tags=ppt.Xml(tp);}
                tags.Elements(P+"tag").Where(t=>(string?)t.Attribute("name")=="PPT_LIVE_XL_SOURCE").Remove();
                tags.Add(new XElement(P+"tag",At("name","PPT_LIVE_XL_SOURCE"),At("val",sid)));Put(z,tp,tags);
            }
            Put(z,cp,chart);z.GetEntry(bp)?.Delete();
            using(var b=z.CreateEntry(bp).Open())b.Write(data);
            Put(z,RelPath(sp),relations);Put(z,sp,slide);Put(z,"[Content_Types].xml",types);
        }
        var result=Read(path,page,id);
        if(result.range!=g.Address||result.kind!=kind||result.sourceId!=(source??old?.sourceId))
            throw Invalid("生成后的图表类型、数据区域或源表引用不一致。");
        for(int r=0;r<g.Rows;r++)for(int c=0;c<g.Cols;c++)
            if(Str(g.Cells[r,c])!=Str(result.rows[r][c]))throw Invalid("工作簿校验失败 "+ExcelGrid.Col(c+1)+(r+1));
        return result;
    }
}
