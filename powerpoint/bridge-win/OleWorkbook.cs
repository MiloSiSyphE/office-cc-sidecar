using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;
using J = System.Text.Json.Nodes.JsonObject;

// Visible Excel OLE objects have their own package relationship on the slide.
// Follow that relationship, not a filename guess or the chart's externalData.
internal static partial class ChartPackage
{
    internal sealed record OleData(int id,string name,string range,object?[][] rows,ExcelNumberFormat?[][] numberFormats,
        bool embedded=true,string progId="Excel.Sheet.12",string reader="pptx-ole-xlsx");

    static (string Path,string Name) OlePart(Package ppt,int page,int id)
    {
        var (slide,frame)=FindFrame(ppt,page,id);
        var nodes=frame.Descendants(P+"oleObj").ToArray();
        if(nodes.Length==0||nodes.Any(e=>!string.Equals((string?)e.Attribute("progId"),"Excel.Sheet.12",StringComparison.OrdinalIgnoreCase)||e.Element(P+"embed")==null))
            throw new InvalidDataException("请选择可见的嵌入式 Excel .xlsx 工作表。外链和旧版 .xls 请在 Office 中处理。");
        // Choice and Fallback may describe the same object twice.
        var refs=nodes.Select(Id).Distinct().ToArray();
        if(refs.Length!=1)throw new InvalidDataException("Excel 对象的内部工作簿引用不一致。");
        var path=ppt.Link(slide,refs[0],"package");
        if(!path.StartsWith("ppt/embeddings/",StringComparison.Ordinal)||
           !path.EndsWith(".xlsx",StringComparison.OrdinalIgnoreCase))
            throw new InvalidDataException("所选对象没有标准内嵌 .xlsx 工作簿。");
        var name=(string?)frame.Element(P+"nvGraphicFramePr")?.Element(P+"cNvPr")?.Attribute("name")??"Excel";
        return (path,name);
    }

    static byte[] Bytes(Package pack,string path)
    {
        using var input=pack.Part(path).Open();
        using var data=new MemoryStream();
        input.CopyTo(data);
        return data.ToArray();
    }

    static OleData ReadOleBook(byte[] bytes,int id,string name)
    {
        using var buffer=new MemoryStream(bytes);
        using var zip=new ZipArchive(buffer,ZipArchiveMode.Read);
        var book=new Package(zip);
        const string wb="xl/workbook.xml";
        var tab=book.Xml(wb).Element(S+"sheets")?.Elements(S+"sheet").FirstOrDefault();
        string sheet=book.Link(wb,Id(tab),"worksheet");
        var content=book.Xml(sheet).Element(S+"sheetData")??throw new InvalidDataException("缺少可见源表数据。");
        int height=1,width=1;
        foreach(var cell in content.Elements(S+"row").Elements(S+"c")){
            if(!cell.Elements().Any(x=>x.Name==S+"v"||x.Name==S+"is"||x.Name==S+"f"))continue;
            string address=Required((string?)cell.Attribute("r"));
            int colChars=address.TakeWhile(c=>c is >= 'A' and <= 'Z').Count();
            if(colChars is <1 or >3||!int.TryParse(address.AsSpan(colChars),NumberStyles.None,CultureInfo.InvariantCulture,out int row)||row<1)
                throw new InvalidDataException("Excel 工作表包含无效的单元格地址。");
            height=Math.Max(height,row);
            width=Math.Max(width,Column(address));
        }
        ExcelGrid.CheckSize(height,width);
        var rows=Cells(book,sheet,book.Optional(wb,"sharedStrings"),height,width);
        var styles=NumberFormats(book);
        var formats=Enumerable.Range(0,height).Select(_=>new ExcelNumberFormat?[width]).ToArray();
        foreach(var cell in content.Elements(S+"row").Elements(S+"c")){
            string address=(string?)cell.Attribute("r")??"";
            int letters=address.TakeWhile(char.IsAsciiLetter).Count();
            if(letters==0||!int.TryParse(address.AsSpan(letters),out int row)||row<1||row>height)continue;
            int col=Column(address);
            if(col>=1&&col<=width&&rows[row-1][col-1] is double)
                formats[row-1][col-1]=CellNumberFormat(cell,styles);
        }
        return new(id,name,ExcelGrid.Area(1,1,height,width),rows,formats);
    }

    // Only a verified blank Excel frame just authored by PowerPoint may use
    // this initialization path. Preserve native shape markup and relationships.
    internal static OleData SeedNativeOle(string file,int page,int id,ExcelGrid grid)
    {
        using(var stream=File.Open(file,FileMode.Open,FileAccess.ReadWrite,FileShare.None))
        using(var zip=new ZipArchive(stream,ZipArchiveMode.Update)){
            var ppt=new Package(zip);
            var (part,name)=OlePart(ppt,page,id);
            var blank=ReadOleBook(Bytes(ppt,part),id,name);
            if(blank.rows.SelectMany(row=>row).Any(value=>value!=null))
                throw new IOException("暂存 OLE 工作簿已有数据，已停止初始化。");
            zip.GetEntry(part)!.Delete();
            using var entry=zip.CreateEntry(part,CompressionLevel.Fastest).Open();
            entry.Write(NewBook(grid,worksheet:true));
        }
        var result=ReadOle(file,page,id);
        CheckOle(grid,result,formats:true);
        RefreshOlePreview(file,page,id);
        return result;
    }

    static Stream OleAsset(string name)=>typeof(ChartPackage).Assembly.GetManifestResourceStream(name)
        ??throw new InvalidDataException("缺少 Excel 对象资源 "+name+"。");

    // Insert the native Office envelope into a closed candidate. COM can then
    // verify the completed workbook and chart without invoking Excel in a hidden window.
    internal static OleData AddOle(string file,int page,ExcelGrid grid,float x,float y,float w,float h,Action<string>? phase=null)
    {
        phase?.Invoke("read_native_ole_template");
        using var markup=OleAsset("ExcelOleFrame.xml");
        var frame=XElement.Load(markup);
        int id;
        using(var stream=File.Open(file,FileMode.Open,FileAccess.ReadWrite,FileShare.None))
        using(var zip=new ZipArchive(stream,ZipArchiveMode.Update)){
            var ppt=new Package(zip);
            string slidePath=FindSlide(ppt,page);
            var slide=ppt.Xml(slidePath);
            var tree=slide.Element(P+"cSld")!.Element(P+"spTree")!;
            var links=ppt.Xml(RelPath(slidePath));
            var types=ppt.Xml("[Content_Types].xml");
            id=checked(slide.Descendants(P+"cNvPr").Max(n=>(int)n.Attribute("id")!)+1);
            var properties=frame.Element(P+"nvGraphicFramePr")!.Element(P+"cNvPr")!;
            properties.SetAttributeValue("id",id);
            properties.SetAttributeValue("name","Excel Live "+id);
            XNamespace a16="http://schemas.microsoft.com/office/drawing/2014/main";
            XNamespace p14="http://schemas.microsoft.com/office/powerpoint/2010/main";
            frame.Descendants(a16+"creationId").Single().SetAttributeValue("id",Guid.NewGuid().ToString("B").ToUpperInvariant());
            frame.Descendants(p14+"modId").Single().SetAttributeValue("val",Random.Shared.NextInt64(1,uint.MaxValue));
            static long Emu(float pt)=>(long)Math.Round(pt*12700);
            foreach(var offset in frame.Descendants(D+"off")){
                offset.SetAttributeValue("x",Emu(x));
                offset.SetAttributeValue("y",Emu(y));
            }
            foreach(var size in frame.Descendants(D+"ext").Where(e=>e.Attribute("cx")!=null)){
                size.SetAttributeValue("cx",Emu(w));
                size.SetAttributeValue("cy",Emu(h));
            }
            phase?.Invoke("write_native_ole_workbook");
            string book=FreePart(zip,"ppt/embeddings/LiveSource",".xlsx");
            string rid=AddSlidePart(zip,links,types,book,"package",OfficeMime+"spreadsheetml.sheet",NewBook(grid,worksheet:true));
            foreach(var ole in frame.Descendants(P+"oleObj")){
                ole.SetAttributeValue(R+"id",rid);
                ole.SetAttributeValue("imgW",Emu(w));
                ole.SetAttributeValue("imgH",Emu(h));
            }
            var end=tree.Element(P+"extLst");
            if(end==null)tree.Add(frame);else end.AddBeforeSelf(frame);
            SetOlePreview(zip,links,types,frame,grid);
            Put(zip,slidePath,slide);
            Put(zip,RelPath(slidePath),links);
            Put(zip,"[Content_Types].xml",types);
        }
        phase?.Invoke("verify_native_ole_package");
        var saved=ReadOle(file,page,id);
        CheckOle(grid,saved,formats:true);
        return saved;
    }

    static string FreePart(ZipArchive zip,string prefix,string ext){
        int index=1;
        while(zip.GetEntry(prefix+index+ext)!=null)index++;
        return prefix+index+ext;
    }

    static string AddSlidePart(ZipArchive zip,XElement links,XElement types,string part,string kind,string mime,byte[] bytes){
        int index=1;
        while(links.Elements().Any(x=>(string?)x.Attribute("Id")=="rId"+index))index++;
        string rid="rId"+index;
        links.Add(Link(rid,kind,"../"+part["ppt/".Length..]));
        types.Add(new XElement(CT+"Override",At("PartName","/"+part),At("ContentType",mime)));
        using var entry=zip.CreateEntry(part,CompressionLevel.Fastest).Open();
        entry.Write(bytes);
        return rid;
    }

    static readonly XNamespace SvgBlip="http://schemas.microsoft.com/office/drawing/2016/SVG/main";
    static void SetOlePreview(ZipArchive zip,XElement links,XElement types,XElement frame,ExcelGrid grid)
    {
        var oleObjects=frame.Descendants(P+"oleObj").ToArray();
        foreach(var ole in oleObjects.Where(n=>n.Parent?.Name.LocalName=="Fallback"||oleObjects.Length==1)){
            if(ole.Element(P+"pic")!=null)continue;
            using var markup=OleAsset("ExcelOleFrame.xml");
            var picture=XElement.Load(markup).Descendants(P+"pic").Single();
            ole.Add(new XElement(picture));
        }
        var pictures=oleObjects.Descendants(P+"pic").ToArray();
        var blips=pictures.Descendants(D+"blip").ToArray();
        if(blips.Length==0)throw Invalid("可见源表缺少可更新的预览结构。");
        foreach(var picture in pictures){
            var bounds=picture.Element(P+"spPr")?.Element(D+"xfrm");
            if(bounds!=null)bounds.ReplaceNodes(frame.Element(P+"xfrm")!.Elements().Select(e=>new XElement(e)));
            picture.Element(P+"blipFill")?.Element(D+"srcRect")?.Remove();
        }
        var geometry=ReadOleFrame(frame);
        foreach(var ole in oleObjects){
            ole.SetAttributeValue("imgW",(long)Math.Round(geometry.W*12700));
            ole.SetAttributeValue("imgH",(long)Math.Round(geometry.H*12700));
        }
        var preview=new OleSheetPreview(grid,geometry);
        string nativeId=AddSlidePart(zip,links,types,FreePart(zip,"ppt/media/LiveSheet",".emf"),"image","image/x-emf",preview.Emf());
        string svgId=AddSlidePart(zip,links,types,FreePart(zip,"ppt/media/LiveSheet",".svg"),"image","image/svg+xml",preview.Svg());
        foreach(var blip in blips){
            blip.SetAttributeValue(R+"embed",nativeId);
            var extList=blip.Element(D+"extLst");
            if(extList==null){extList=new XElement(D+"extLst");blip.Add(extList);}
            extList.Elements(D+"ext").Where(x=>x.Element(SvgBlip+"svgBlip")!=null).Remove();
            extList.Add(new XElement(D+"ext",At("uri","{96DAC541-7B7A-43D3-8B79-37D633B846F1}"),
                new XElement(SvgBlip+"svgBlip",new XAttribute(R+"embed",svgId))));
        }
    }

    internal static void RefreshOlePreview(string file,int page,int id,OleEditing.Frame? layout=null){
        using var stream=File.Open(file,FileMode.Open,FileAccess.ReadWrite,FileShare.None);
        using var zip=new ZipArchive(stream,ZipArchiveMode.Update);
        var ppt=new Package(zip);
        var (slidePath,frame)=FindFrame(ppt,page,id);
        var (part,name)=OlePart(ppt,page,id);
        var source=ReadOleBook(Bytes(ppt,part),id,name);
        var grid=ExcelGrid.FromRows(source.rows,source.numberFormats);
        if(layout is not null){
            static long Emu(float pt)=>(long)Math.Round(pt*12700);
            var xfrm=frame.Element(P+"xfrm")!;
            xfrm.Element(D+"off")!.SetAttributeValue("x",Emu(layout.X));
            xfrm.Element(D+"off")!.SetAttributeValue("y",Emu(layout.Y));
            xfrm.Element(D+"ext")!.SetAttributeValue("cx",Emu(layout.W));
            xfrm.Element(D+"ext")!.SetAttributeValue("cy",Emu(layout.H));
        }
        var rels=ppt.Xml(RelPath(slidePath));
        var types=ppt.Xml("[Content_Types].xml");
        SetOlePreview(zip,rels,types,frame,grid);
        Put(zip,slidePath,ppt.Xml(slidePath));
        Put(zip,RelPath(slidePath),rels);
        Put(zip,"[Content_Types].xml",types);
    }

    internal static HashSet<string> ExclusiveOlePreviews(ZipArchive zip,int page,int id)
    {
        var exclusive=new HashSet<string>(StringComparer.Ordinal);
        var ppt=new Package(zip);
        try{
            var (slide,frame)=FindFrame(ppt,page,id);
            var picture=frame.Descendants(P+"oleObj").Descendants(P+"pic");
            var previewIds=picture.Descendants().Where(n=>n.Name==D+"blip"||n.Name==SvgBlip+"svgBlip")
                .Attributes(R+"embed").ToArray();
            var references=ppt.Xml(slide).Descendants().Attributes().Where(a=>a.Name.Namespace==R).ToArray();
            var partNames=previewIds.GroupBy(a=>a.Value).Where(g=>references.Count(r=>r.Value==g.Key)==g.Count())
                .Select(g=>ppt.Link(slide,g.Key,"image")).Where(p=>p.StartsWith("ppt/media/",StringComparison.Ordinal)).ToArray();
            if(partNames.Length==0)return exclusive;
            var targets=zip.Entries.Where(e=>e.FullName.EndsWith(".rels",StringComparison.Ordinal))
                .SelectMany(e=>ppt.Xml(e.FullName).Elements(Rel+"Relationship"))
                .Select(n=>Uri.UnescapeDataString((string?)n.Attribute("Target")??"").Split('/')[^1])
                .ToLookup(s=>s,StringComparer.OrdinalIgnoreCase);
            foreach(var part in partNames){
                // Any second relationship to the same filename makes it
                // ineligible, including aliases and shared masters.
                if(targets[Path.GetFileName(part)].Count()==1)exclusive.Add(part);
            }
        }catch(InvalidDataException){
            // Treat uncertain ownership as real content in the comparison.
        }
        return exclusive;
    }

    internal static OleEditing.Frame ReadOleFrame(string file,int page,int id)
    {
        using var stream=File.OpenRead(file);
        using var zip=new ZipArchive(stream,ZipArchiveMode.Read);
        var (_,frame)=FindFrame(new Package(zip),page,id);
        return ReadOleFrame(frame);
    }

    static OleEditing.Frame ReadOleFrame(XElement frame)
    {
        var transform=frame.Element(P+"xfrm")!;
        var offset=transform.Element(D+"off")!;
        var size=transform.Element(D+"ext")!;
        static float Points(XElement node,string attribute)=>(long)node.Attribute(attribute)!/12700f;
        return new(Points(offset,"x"),Points(offset,"y"),Points(size,"cx"),Points(size,"cy"));
    }

    internal static OleData ReadOle(string file,int page,int id)
    {
        using var stream=File.Open(file,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete);
        using var zip=new ZipArchive(stream,ZipArchiveMode.Read);
        var ppt=new Package(zip);
        var (part,name)=OlePart(ppt,page,id);
        return ReadOleBook(Bytes(ppt,part),id,name);
    }

    internal static OleData WriteOle(string file,int page,int id,ExcelGrid input,J options)
    {
        ExcelGrid expected;
        using(var stream=File.Open(file,FileMode.Open,FileAccess.ReadWrite,FileShare.None))
        using(var zip=new ZipArchive(stream,ZipArchiveMode.Update)){
            var ppt=new Package(zip);
            var (part,name)=OlePart(ppt,page,id);
            var bytes=Bytes(ppt,part);
            var old=ReadOleBook(bytes,id,name);
            var (row,col)=ExcelGrid.Start(options);
            expected=options["start"]==null?input:ExcelGrid.FromRows(old.rows).Patch(input,row,col);
            byte[] updated=UpdateBook(bytes,expected,old.rows,options,worksheet:true);
            zip.GetEntry(part)!.Delete();
            using var entry=zip.CreateEntry(part,CompressionLevel.Fastest).Open();
            entry.Write(updated);
        }
        var result=ReadOle(file,page,id);
        CheckOle(expected,result);
        RefreshOlePreview(file,page,id);
        return result;
    }

    internal static object?[][] ChartSourceRows(object?[][] rows,object?[] targetHeaders)
    {
        var source=rows[0].Select(Str).ToArray();
        if(!string.Equals(Str(targetHeaders[0]),source[0],StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("源表分类列与目标图表不同。请核对表头后重新建立绑定。");
        var columns=targetHeaders.Select(name=>{
            var matches=Enumerable.Range(0,source.Length).Where(i=>string.Equals(source[i],Str(name),StringComparison.OrdinalIgnoreCase)).ToArray();
            if(matches.Length!=1)throw new ArgumentException($"可见源表缺少唯一的列「{Str(name)}」。");
            return matches[0];
        }).ToArray();
        return rows.Select(r=>columns.Select(i=>r[i]).ToArray()).ToArray();
    }

    // Office may write only 15 significant decimal digits on round-trip.
    static bool SameCell(object? a,object? b)
        =>a is double x&&b is double y
            ?Math.Abs(x-y)<=5e-15*Math.Max(1,Math.Max(Math.Abs(x),Math.Abs(y)))
            :Equals(a,b);

    internal static bool SameCells(object?[][] a,object?[][] b)
        =>a.Length==b.Length&&a.Zip(b).All(r=>r.First.Length==r.Second.Length&&
            r.First.Zip(r.Second).All(c=>SameCell(c.First,c.Second)));

    internal static void CheckOle(ExcelGrid expected,OleData actual,bool formats=false)
    {
        if(actual.rows.Length>expected.Rows||actual.rows[0].Length>expected.Cols)
            throw new IOException("可见 Excel 源表的保存范围与预期不一致。");
        for(int r=0;r<expected.Rows;r++)
            for(int c=0;c<expected.Cols;c++){
                object? value=r<actual.rows.Length&&c<actual.rows[r].Length?actual.rows[r][c]:null;
                if(!SameCell(expected.Cells[r,c],value))
                    throw new IOException($"可见 Excel 源表核验失败。单元格 {ExcelGrid.Col(c+1)}{r+1} 保存前后的值不同。");
                if(formats&&value is double&&expected.NumberFormat(r,c) is { } format&&
                    !format.Equivalent(actual.numberFormats[r][c]??ExcelNumberFormat.General))
                    throw new IOException($"可见 Excel 源表核验失败。单元格 {ExcelGrid.Col(c+1)}{r+1} 保存前后的数字格式不同。");
            }
    }
}
