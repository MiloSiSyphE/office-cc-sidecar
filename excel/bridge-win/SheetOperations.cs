using System.Globalization;

namespace ExcelLive;

internal sealed partial class ExcelComClient
{
    object Catalog()
    {
        var tabs=Enumerate(book.Object("Sheets"), sheet=>{
            string name=sheet.Text("Name");
            int type=sheet.Int("Type");
            if(type!=-4167) return new {name,type};
            var used=sheet.Object("UsedRange");
            return new {name,type,range=used.Address(),visible=sheet.Int("Visible"),
                tables=Enumerate(sheet.Object("ListObjects"),t=>new{name=t.Text("Name"),range=t.Object("Range").Address()}),
                pivots=Enumerate(sheet.Object("PivotTables"),t=>new{name=t.Text("Name"),range=t.Object("TableRange2").Address()}),
                charts=SampleNames(sheet.Object("ChartObjects"),100),shapes=SampleNames(sheet.Object("Shapes"),100)};
        });
        return new { workbook=Workbook, readOnly=book.Get("ReadOnly"), sheets=tabs,
            slicerCaches=Probe(()=>SampleNames(book.Object("SlicerCaches"),100),[]),
            names=Probe(()=>SampleNames(book.Object("Names"),100),[]),
            connections=Probe(()=>SampleNames(book.Object("Connections"),100),[]),
            queries=Probe(()=>SampleNames(book.Object("Queries"),100),[]),nameSampleLimit=100 };
    }
    object InspectRange(Com area)
    {
        var cell=area.Object("Cells").Object("Item",1,1);
        var font=cell.Object("Font");
        var fill=cell.Object("Interior");
        var validation=Probe(()=>cell.Maybe("Validation"));
        object? raw=cell.Get("Value2");
        return new {workbook=Workbook,sheet=Arg("sheet"),range=area.Address(),rows=area.Object("Rows").Int("Count"),
            columns=area.Object("Columns").Int("Count"),@object=RangeObject(area),first=new{
                address=cell.Address(),value=Cells.Error(raw)??raw,display=cell.Text("Text"),formula=cell.Get("Formula"),
                format=cell.Text("NumberFormat"),bgColor=fill.Get("Color"),
                bgColorHex=Probe(()=>fill.Int("Pattern")==-4142 ? null : Cells.HexColor(fill.Int("Color"))),
                fontColorHex=Probe(()=>Cells.HexColor(font.Int("Color"))),italic=Probe(()=>font.Get("Italic")),
                horizontalAlign=Probe(()=>VisualRules.Label(RangeStyle.Horizontal,cell.Int("HorizontalAlignment"))),
                verticalAlign=Probe(()=>VisualRules.Label(RangeStyle.Vertical,cell.Int("VerticalAlignment"))),
                wrapText=Probe(()=>cell.Get("WrapText")),
                borders=Probe(()=>new[]{"left","top","bottom","right"}.Select((side,i)=>{
                    var edge=cell.Object("Borders").Item(7+i);
                    int lineStyle=edge.Int("LineStyle");
                    return new {side,lineStyle,colorHex=lineStyle==-4142?
                        null:Cells.HexColor(edge.Int("Color"))};
                }).ToArray()),
                bold=font.Get("Bold"),fontSize=font.Get("Size"),fontColor=font.Get("Color"),fontName=font.Text("Name"),
                merged=cell.Get("MergeCells"),mergeArea=cell.Object("MergeArea").Address(),
                note=Probe(()=>cell.Maybe("Comment")?.Text("Text")),
                validationType=Probe(()=>validation?.Int("Type")),rule=Probe(()=>validation?.Text("Formula1")),
                conditionalFormats=cell.Object("FormatConditions").Int("Count"),
                directPrecedents=Probe(()=>cell.Object("DirectPrecedents").Address()),
                directDependents=Probe(()=>cell.Object("DirectDependents").Address())
            }};
    }

    object FindCells(Com sheet)
    {
        var area=Opt("range")==null ? sheet.Object("UsedRange") : RectangleArg(sheet);
        int left=area.Int("Column"),top=area.Int("Row"),width=area.Object("Columns").Int("Count");
        long total=(long)width*area.Object("Rows").Int("Count");
        long offset=args.TryGetProperty("offset",out var pos)?pos.GetInt64():0;
        long end=Math.Min(total,offset+250000);
        string key=Arg("text");
        var mode=Flag("case_sensitive")? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
        var hits=new List<object>();
        bool formulas=Flag("formulas");
        while(offset<end && hits.Count<200)
        {
            using var batch=scope.Batch();
            int row=top+(int)(offset/width);
            int count=Math.Min(Math.Max(1,30000/width),top+area.Object("Rows").Int("Count")-row);
            var part=sheet.Range($"{new Cell(row,left)}:{new Cell(row+count-1,left+width-1)}");
            var values=part.Get(formulas?"Formula":"Value2");
            for(int i=(int)(offset%width);i<count*width && offset<end && hits.Count<200;i++,offset++)
            {
                var raw=Cells.At(values,i/width,i%width);
                string text=Cells.Error(raw)??Convert.ToString(raw,CultureInfo.InvariantCulture)??"";
                if(formulas&&!text.StartsWith('='))continue;
                int at=text.IndexOf(key,mode);
                if(at>=0)hits.Add(new{address=new Cell(row+i/width,left+i%width).ToString(),snippet=Clip(text[Math.Max(0,at-40)..],300)});
            }
        }
        return new {sheet=Arg("sheet"),matches=hits,nextOffset=offset<total?(long?)offset:null};
    }

    object EditRange(Com sheet,Com range,string address)
    {
        string action=Arg("action"),targetSheet=Arg("sheet"),target=address;
        switch(action)
        {
            case "copy": case "copy_values":
                var dest=Cell.Parse(Need("dest_cell"));
                targetSheet=Opt("dest_sheet")??targetSheet;
                int rows=range.Object("Rows").Int("Count"),cols=range.Object("Columns").Int("Count");
                var last=new Cell(dest.Row+rows-1,dest.Col+cols-1);last.Check();
                if(action=="copy_values"&&(long)rows*cols>10000)throw new ArgumentException("Split values into 10,000-cell blocks.");
                target=$"{dest}:{last}";
                var output=Sheet(targetSheet).Range(target);
                if(Convert.ToDouble(app.Object("WorksheetFunction").Call("CountA",output.Raw))!=0)Confirm();
                if(action=="copy")range.Call("Copy",output.Raw);
                else {
                    var matrix=Cells.Matrix(range.Get("Value2"),rows,cols);
                    var values=Cells.Input(System.Text.Json.JsonSerializer.SerializeToElement(matrix),false);
                    output.Set("Value2",values);
                }
                break;
            case "clear":case "clear_contents":case "clear_formats":
                Confirm();
                range.Call(action=="clear"?"Clear":action=="clear_contents"?"ClearContents":"ClearFormats");break;
            case "fill_down":case "fill_right":Confirm();range.Call(action=="fill_down"?"FillDown":"FillRight");break;
            case "merge":Confirm();range.Call("Merge");break;
            case "unmerge":range.Call("UnMerge");break;
            case "insert_down":case "insert_right":Confirm();range.Call("Insert",action=="insert_down"?-4121:-4161);break;
            case "delete_up":case "delete_left":Confirm();range.Call("Delete",action=="delete_up"?-4162:-4159);break;
            case "note":
                var (first,end)=Cell.Rectangle(Arg("range"));
                if(first!=end)throw new ArgumentException("Use one cell for a note.");
                string value=Need("text");
                var note=range.Maybe("Comment");
                if(note!=null){Confirm();note.Call("Text",value);}
                else range.Call("AddComment",value);
                break;
            case "remove_note":Confirm();range.Call("ClearComments");break;
            case "select":WorkbookAnchor.ActivateSheet(app,sheet);range.Call("Select");break;
            case "deduplicate":
                Confirm();
                var keys=Scalars("columns").Select(v=>v is double x && x%1==0 ?
                    (object)FieldNumber((int)x,range.Object("Columns").Int("Count")):throw new ArgumentException("Expected integral column indices.")).Distinct().ToArray();
                if(keys.Length==0)throw new ArgumentException("Supply key columns.");
                range.Call("RemoveDuplicates",keys,1);
                break;
            default:
                var span=range.Object(action.EndsWith("_rows",StringComparison.Ordinal)?"EntireRow":"EntireColumn");
                switch(action.Split('_')[0])
                {
                    case "hide":case "show":span.Set("Hidden",action.StartsWith("hide",StringComparison.Ordinal));break;
                    case "autofit":span.Call("AutoFit");break;
                    case "group":case "ungroup":span.Call(action.StartsWith("un",StringComparison.Ordinal)?"Ungroup":"Group");break;
                    default:throw new ArgumentException("Invalid range operation");
                }
                break;
        }
        return new {workbook=Workbook,action,sheet=targetSheet,range=target};
    }

    object ModifyTable(Com sheet)
    {
        string action=Arg("action");
        var table=sheet.Object("ListObjects").Item(Arg("table_name"));
        if(table.Text("Name")!=Arg("table_name"))throw new ArgumentException("Recheck the table name.");
        var columns=table.Object("ListColumns");
        switch(action)
        {
            case "rename":table.Set("Name",Need("name"));break;
            case "style":table.Set("TableStyle",Need("name"));break;
            case "resize":Confirm();table.Call("Resize",RectangleArg(sheet).Raw);break;
            case "show_totals": case "hide_totals":table.Set("ShowTotals",action=="show_totals");break;
            case "total_function":
                var column=columns.Item(Need("column"));
                int operation=Need("function") switch {"sum"=>1,"average"=>2,"count"=>3,"count_numbers"=>4,"min"=>5,"max"=>6,"none"=>0,_=>throw new ArgumentException("Invalid totals function")};
                table.Set("ShowTotals",true);column.Set("TotalsCalculation",operation);break;
            case "add_column":
                string newName=Need("column");
                if(Probe(()=>columns.Maybe("Item",newName))!=null)throw new ArgumentException("Column exists");
                var added=columns.Object("Add");
                try{added.Set("Name",newName);}
                catch {added.Call("Delete");throw;}
                break;
            case "calculated_column":
                Confirm();
                string formula=Need("formula");
                if(!formula.StartsWith('='))throw new ArgumentException("Expected = formula.");
                columns.Item(Need("column")).Object("DataBodyRange").Set("Formula",formula);break;
            case "clear_filters":
                var filter=table.Object("AutoFilter");
                if(filter.Get("FilterMode") is true)filter.Call("ShowAllData");
                break;
            case "band_rows":table.Set("ShowTableStyleRowStripes",Flag("enabled",true));break;
            case "unlist":
                Confirm();string prior=table.Object("Range").Address();
                table.Call("Unlist");return new{action,range=prior};
        }
        return new {sheet=Arg("sheet"),name=table.Text("Name"),range=table.Object("Range").Address(),columns=SampleNames(columns,100),totals=table.Get("ShowTotals")};
    }

    object DefinedName()
    {
        string name=Arg("name"), action=Arg("action");
        if (name.Contains('!')||name.StartsWith("_xlnm.",StringComparison.OrdinalIgnoreCase)||name.Equals("_FilterDatabase",StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("Use an ordinary workbook name.");
        var names=book.Object("Names");
        var existing=Probe(()=>names.Maybe("Item",name));
        if (action!="create" && existing==null)throw new ArgumentException("Name not found.");
        if(action=="delete"){Confirm();existing!.Call("Delete");return new{name,action};}
        var sheet=Sheet(Need("sheet"));
        string formula="='"+sheet.Text("Name").Replace("'","''")+"'!"+RectangleArg(sheet).Text("Address",true,true,1);
        if(action=="create")
        {
            if(existing!=null)throw new ArgumentException("Name already exists.");
            names.Call("Add",name,formula);
        }
        else {Confirm();existing!.Set("RefersTo",formula);}
        return new {name,action,refersTo=names.Item(name).Text("RefersTo")};
    }

    void Validation(Com range)
    {
        string action=Arg("action");
        var rule=range.Object("Validation");
        if(action=="clear"){Confirm();rule.Call("Delete");return;}
        int kind=action switch{"whole"=>1,"decimal"=>2,"list"=>3,"date"=>4,"length"=>6,"custom"=>7,_=>throw new ArgumentException("Invalid validation")};
        string expr=Need("formula1");
        bool between=kind is not (3 or 7);
        string? other=between?Need("formula2"):null;
        if(expr.Length>255 || other?.Length>255)throw new ArgumentException("Use named ranges for long rules.");
        // On one cell Excel's SpecialCells can escape the requested range.
        bool hasRules=Convert.ToDouble(range.Get("CountLarge"))==1
            ? HasValidation(rule) : Probe(()=>range.Maybe("SpecialCells",-4174))!=null;
        if(hasRules)Confirm();
        // Excel's Modify method accepts the same five parameters as Add.
        rule.Call(hasRules?"Modify":"Add",kind,1,1,expr,other==null?Type.Missing:other);
        rule.Set("ShowError",true);
        if(Opt("message") is string message)rule.Set("ErrorMessage",message);
    }

    void Conditional(Com range)
    {
        var rules=range.Object("FormatConditions");
        var action=Arg("action");
        if(action=="clear"){Confirm(); rules.Call("Delete");return;}
        if(action=="color_scale"){rules.Call("AddColorScale",3);return;}
        int color=Cells.OleColor(Opt("color")??"#FFE5D0");
        if(action=="data_bar"){rules.Object("AddDatabar").Object("BarColor").Set("Color",color);return;}
        string formula=Need("formula");
        var rule=action=="formula"?rules.Object("Add",2,Type.Missing,formula):rules.Object("Add",1,action=="greater"?5:action=="less"?6:3,formula);
        rule.Object("Interior").Set("Color",color);
    }

    object View(Com sheet)
    {
        var action=Arg("action");
        if(action is "show" or "hide")sheet.Set("Visible",action=="show"?-1:0);
        else
        {
            WorkbookAnchor.ActivateSheet(app,sheet);
            var window=app.Frame;
            switch(action)
            {
                case "goto":sheet.Range(Cell.Parse(Need("cell")).ToString()).Call("Select");break;
                case "freeze":case "unfreeze":
                    var cell=action=="freeze"?Cell.Parse(Need("cell")):new Cell(1,1);
                    window.Set("FreezePanes",false);
                    window.Set("SplitRow",cell.Row-1);
                    window.Set("SplitColumn",cell.Col-1);
                    if(action=="freeze"&&cell!=new Cell(1,1))window.Set("FreezePanes",true);
                    break;
                case "zoom":
                    int pct=Number("percent");
                    if(pct<10||pct>400)throw new ArgumentException("Zoom must be 10–400.");
                    window.Set("Zoom",pct);break;
                case "gridlines":window.Set("DisplayGridlines",args.GetProperty("enabled").GetBoolean());break;
            }
        }
        return new {sheet=sheet.Text("Name"),action,visible=sheet.Int("Visible")};
    }
    object Layout(Com sheet)
    {
        if(args.EnumerateObject().Count()<=1) throw new ArgumentException("Provide at least one layout setting.");
        if(Opt("tab_color") is string color)sheet.Object("Tab").Set("Color",Cells.OleColor(color));
        var page=sheet.Object("PageSetup");
        if(Opt("print_area") is string print)page.Set("PrintArea",print=="all"?"":RectangleArg(sheet,"print_area").Address());
        if(args.TryGetProperty("landscape",out var landscape))page.Set("Orientation",landscape.GetBoolean()?2:1);
        foreach(string key in new[]{"fit_wide","fit_tall"})
            if(args.TryGetProperty(key,out var n)){
                page.Set("Zoom",false); int value=n.GetInt32();
                page.Set(key=="fit_wide"?"FitToPagesWide":"FitToPagesTall",value==0?false:value);
            }
        if(Opt("header") is string header)page.Set("CenterHeader",header);
        if(Opt("footer") is string footer)page.Set("CenterFooter",footer);
        return new{sheet=Arg("sheet"),printArea=page.Text("PrintArea"),orientation=page.Int("Orientation")};
    }

    object FileOutput(string tool)
    {
        string path=Arg("path");
        if(!Path.IsPathFullyQualified(path) || path.StartsWith(@"\\") || path[2..].Contains(':'))
            throw new ArgumentException("Use a full local destination path.");
        path=Path.GetFullPath(path);
        string? folder=Path.GetDirectoryName(path);
        if (!Directory.Exists(folder) || File.Exists(path) || Directory.Exists(path))
            throw new InvalidOperationException("Create the folder first and use an unused file name.");
        string ext=Path.GetExtension(path).ToLowerInvariant();
        if(tool=="export_sheet_pdf")
        {
            if(ext!=".pdf")throw new ArgumentException("Expected a new .pdf file.");
            Sheet(Arg("sheet")).Call("ExportAsFixedFormat",0,path,0,true,false);
        }
        else
        {
            if(ext is not (".xlsb" or ".xls" or ".xlsx" or ".xlsm")||!ext.Equals(Path.GetExtension(Workbook),StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("Keep the workbook file extension. First save a new untitled workbook in Excel.");
            book.Call("SaveCopyAs",path);
        }
        var file=new FileInfo(path);
        if(!file.Exists||file.Length==0)throw new IOException("Excel did not produce an output.");
        return new {file=file.FullName,bytes=file.Length,workbook=Workbook};
    }
}
