using System.Globalization;
using System.IO.Compression;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using J = System.Text.Json.Nodes.JsonObject;

internal static partial class ChartPackage
{
    static readonly CultureInfo Inv=CultureInfo.InvariantCulture;
    sealed record Tab(string name,string path,int index);
    sealed record Region(string name,string sheet,string range,string kind);
    static readonly Regex CellRange = new(@"^\$?(?<a>[A-Za-z]{1,3})\$?(?<r>[1-9][0-9]{0,6})(?::\$?(?<b>[A-Za-z]{1,3})\$?(?<s>[1-9][0-9]{0,6}))?$",RegexOptions.CultureInvariant);
    const string Wb="xl/workbook.xml";

    static (int row,int col,int height,int width) Range(string text){
        var match=CellRange.Match(text.Trim());
        if(!match.Success)throw new ArgumentException("请指定一个规则矩形，例如 A1:D20。");
        int col=Column(match.Groups["a"].Value.ToUpperInvariant());
        int row=int.Parse(match.Groups["r"].Value,Inv);
        int endCol=match.Groups["b"].Success?Column(match.Groups["b"].Value.ToUpperInvariant()):col;
        int endRow=match.Groups["s"].Success?int.Parse(match.Groups["s"].Value,Inv):row;
        int h=endRow-row+1,w=endCol-col+1;
        if(endCol>16384||endRow>1048576)throw new ArgumentException("区域超出 Excel 工作表范围。");
        ExcelGrid.CheckSize(h,w);
        return (row,col,h,w);
    }

    static string Address(int row,int col,int height,int width)
        =>$"{ExcelGrid.Col(col)}{row}:{ExcelGrid.Col(col+width-1)}{row+height-1}";

    static T OpenLocal<T>(string path,Func<Package,XElement,Tab[],Region[],T> run){
        if(!Path.IsPathFullyQualified(path)||!path.EndsWith(".xlsx",StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("请明确选择一个本地 .xlsx 文件。");
        using var file=File.Open(path,FileMode.Open,FileAccess.Read,FileShare.Read);
        using var zip=new ZipArchive(file,ZipArchiveMode.Read);
        var book=new Package(zip);
        var root=book.Xml(Wb);
        var tabs=root.Element(S+"sheets")?.Elements(S+"sheet").Select((sheet,index)=>(sheet,index))
            .Select(item=>new Tab(Required((string?)item.sheet.Attribute("name")),Id(item.sheet),item.index)).ToArray()??[];
        var worksheets=new List<Tab>();
        foreach(var tab in tabs){
            try{worksheets.Add(tab with{path=book.Link(Wb,tab.path,"worksheet")});}
            catch(InvalidDataException){/* Ignore chart sheets. */}
        }
        var regions=new List<Region>();
        foreach(var item in root.Element(S+"definedNames")?.Elements(S+"definedName")??[]){
            if((string?)item.Attribute("hidden") is "1" or "true"||((string?)item.Attribute("name"))?.StartsWith("_xlnm.")==true)continue;
            var formula=item.Value.Trim();int mark=formula.LastIndexOf('!');
            if(mark<=0)continue;
            string sheet=formula[..mark].Trim('\'').Replace("''","'");
            if(!worksheets.Any(t=>t.name==sheet)||!CellRange.IsMatch(formula[(mark+1)..]))continue;
            if((int?)item.Attribute("localSheetId") is int scope&&!worksheets.Any(t=>t.index==scope&&t.name==sheet))continue;
            regions.Add(new Region(Required((string?)item.Attribute("name")),sheet,formula[(mark+1)..],"name"));
        }
        foreach(var tab in worksheets)
            foreach(var table in book.Xml(tab.path).Element(S+"tableParts")?.Elements(S+"tablePart")??[]){
                var definition=book.Xml(book.Link(tab.path,Id(table),"table"));
                regions.Add(new Region(Required((string?)definition.Attribute("displayName")),tab.name,Required((string?)definition.Attribute("ref")),"table"));
            }
        return run(book,root,worksheets.ToArray(),regions.ToArray());
    }

    internal static object InspectLocal(string path)=>OpenLocal(path,(_,_,sheets,areas)=>new{
        name=Path.GetFileName(path),sheets=sheets.Select(x=>x.name),areas
    });

    internal static J ReadLocal(J args){
        string path=args.S("path");
        return OpenLocal(path,(book,root,tabs,areas)=>{
            string sheet=args.S("sheet"),address=args.S("range"),named=args.S("named");
            if(named.Length>0){
                var found=areas.Where(r=>string.Equals(r.name,named,StringComparison.OrdinalIgnoreCase)&&
                    (sheet.Length==0||string.Equals(r.sheet,sheet,StringComparison.OrdinalIgnoreCase))).ToArray();
                if(found.Length!=1)throw new ArgumentException("找不到唯一的表或命名区域，请明确工作表及范围。");
                sheet=found[0].sheet;address=found[0].range;
            }
            if(sheet.Length==0&&tabs.Length==1)sheet=tabs[0].name;
            var tab=tabs.SingleOrDefault(x=>string.Equals(x.name,sheet,StringComparison.OrdinalIgnoreCase))
                ??throw new ArgumentException($"找不到工作表「{sheet}」。请选择确切的工作表。");
            var (row,col,h,w)=Range(address);
            int[] columns=args["columns"] is JsonArray mapping?mapping.Select(x=>x!.GetValue<int>()).ToArray():Enumerable.Range(1,w).ToArray();
            if(columns.Length==0||columns.Distinct().Count()!=columns.Length||columns.Any(x=>x<1||x>w))
                throw new ArgumentException("列映射须为范围内不重复的一组列号。");
            var dest=columns.Select((relative,index)=>(column:relative+col-1,index)).ToDictionary(x=>x.column,x=>x.index);
            var values=Enumerable.Range(0,h).Select(_=>new object?[columns.Length]).ToArray();
            var formats=Enumerable.Range(0,h).Select(_=>new string?[columns.Length]).ToArray();
            var numberFormats=Enumerable.Range(0,h).Select(_=>new ExcelNumberFormat?[columns.Length]).ToArray();
            var dictionary=book.OptionalPart(Wb,"sharedStrings");
            var strings=dictionary==null?Array.Empty<string>():book.Xml(dictionary).Elements(S+"si").Select(Text).ToArray();
            var styles=NumberFormats(book);
            var calc=root.Element(S+"calcPr");
            bool recalc=(string?)calc?.Attribute("fullCalcOnLoad") is "1" or "true"||
                (string?)calc?.Attribute("forceFullCalc") is "1" or "true";
            bool epoch1904=(string?)root.Element(S+"workbookPr")?.Attribute("date1904") is "1" or "true";
            int formulas=0;
            foreach(var cell in (book.Xml(tab.path).Element(S+"sheetData")??throw Invalid("缺少工作表数据。")).Elements(S+"row").Elements(S+"c")){
                string name=(string?)cell.Attribute("r")??"";
                int letters=name.TakeWhile(char.IsAsciiLetter).Count();
                if(letters==0||!int.TryParse(name.AsSpan(letters),out int r)||r<row||r>=row+h)continue;
                if(!dest.TryGetValue(Column(name.ToUpperInvariant()),out int c))continue;
                if(cell.Element(S+"f")!=null){
                    formulas++;
                    if(recalc||cell.Element(S+"v")==null||string.IsNullOrEmpty(cell.Element(S+"v")?.Value))
                        throw new ArgumentException($"{tab.name}!{name} 的公式无可用的近期计算值。请在 Excel 重新计算并保存。");
                }
                object? v=DecodeCell(cell,strings,name);
                var format=CellNumberFormat(cell,styles);
                if(v is double number){
                    if(format.id is >=14 and <=22 or >=45 and <=47||
                        Regex.IsMatch(format.code??"", @"(^|[^\\])[ymd]{2,}",RegexOptions.IgnoreCase)){
                        double oa=epoch1904?number+1462:number<60?number+1:number;
                        try{
                            var time=DateTime.FromOADate(oa);
                            v=time.ToString(time.TimeOfDay==TimeSpan.Zero?"yyyy-MM-dd":"yyyy-MM-dd HH:mm:ss",Inv);
                        }catch(ArgumentException){throw new ArgumentException($"日期格式无效：{tab.name}!{name}。");}
                    }else{
                        numberFormats[r-row][c]=format;
                        formats[r-row][c]=format.Display(number)??number.ToString("G15",Inv);
                    }
                }
                values[r-row][c]=v;
            }
            if(values[0].Any(x=>string.IsNullOrWhiteSpace(Str(x))))throw new ArgumentException("所选区域的首行须包含每列的表头。请检查范围和缺列。");
            var required=args["headers"] as JsonArray;
            if(required!=null&&!values[0].Select(Str).SequenceEqual(required.Select(x=>x!.GetValue<string>()),StringComparer.Ordinal))
                throw new InvalidOperationException("新区域的表头或列顺序与原引用不同。请核对后新建引用。");
            var display=values.Take(9).Select((line,r)=>line.Select((cell,c)=>formats[r][c]??Str(cell)).ToArray()).ToArray();
            var percentColumns=Enumerable.Range(0,columns.Length).Where(c=>formats.Skip(1).Any(line=>line[c]?.EndsWith('%')==true))
                .Select(c=>c+1).ToArray();
            var stamp=new FileInfo(path);
            return Wire.Obj(new{path,name=Path.GetFileName(path),sheet=tab.name,range=Address(row,col,h,w),named,
                columns,headers=values[0].Select(Str),rowCount=h,columnCount=columns.Length,rows=values,preview=display,
                numberFormats,percentColumns,formulas,fileSize=stamp.Length,modifiedAt=stamp.LastWriteTimeUtc,readAt=DateTimeOffset.UtcNow});
        });
    }
}
