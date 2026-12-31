using System.Globalization;

namespace ExcelLive;

internal sealed partial class ExcelComClient
{
    static double Measure(object? value) => value is double or float or int or long or decimal or short
        ? Convert.ToDouble(value,CultureInfo.InvariantCulture)
        : throw new InvalidOperationException("未返回可核对的数字。");

    static void RequireReadback(bool condition,string context)
    {
        if (!condition) throw new InvalidOperationException($"Excel 回读不一致：{context}");
    }

    string AdvancedEdit(Com sheet,AdvancedStep step)
    {
        if (!VisualSame(sheet.Text("Name"),step.Sheet)) throw new InvalidOperationException("工作表与批次授权不符。");
        if (step.Action=="series_axis") return ChangeAdvancedAxis(sheet,step);
        var range=sheet.Range(step.Range!);
        RequireReadback(Cell.Rectangle(range.Address())==Cell.Rectangle(step.Range!),"区域 "+step.Range);
        switch (step.Action)
        {
            case "list" or "ratio":
                return AdvancedValidation(range,step);
            case "one_page":
                var page=sheet.Object("PageSetup");
                page.Set("PrintArea",range.Text("Address",true,true,1));
                page.Set("Zoom",false);
                page.Set("FitToPagesWide",1);
                page.Set("FitToPagesTall",1);
                var area=page.Text("PrintArea");
                RequireReadback(page.Get("Zoom") is false && page.Int("FitToPagesWide")==1&&
                    page.Int("FitToPagesTall")==1&&Cell.Rectangle(area)==Cell.Rectangle(step.Range!),"单页打印区域和缩放");
                return $"已核对打印区域 {area}，1 页宽 × 1 页高。";
            case "fill":
                var fill=range.Object("Interior");
                int color=Cells.OleColor(step.Text!);
                fill.Set("Color",color);
                RequireReadback(fill.Int("Color")==color,"填充颜色");
                return $"填充颜色 {step.Text}。";
            case "number_format":
                range.Set("NumberFormat",step.Text);
                RequireReadback(range.Text("NumberFormat")==step.Text,"数字格式");
                return $"显示格式 {step.Text}。";
            case "row_height" or "column_width":
                bool height=step.Action=="row_height";
                string property=height?"RowHeight":"ColumnWidth";
                double requested=step.Number!.Value;
                range.Set(property,requested);
                double actual=Measure(range.Get(property));
                // Excel rounds the requested size to a device pixel.
                RequireReadback(actual>0 && Math.Abs(actual-requested)<=(height?1:0.5),property);
                return height?$"整行高度 {actual:0.##} 磅。":$"整列宽度 {actual:0.##} 字符。";
            default: throw new ArgumentException("Unsupported advanced action.");
        }
    }

    static bool HasValidation(Com rule)
    {
        // SpecialCells(xlCellTypeAllValidation) on a single blank cell may
        // search the entire sheet and report a rule from a different cell.
        try { _=rule.Int("Type");return true; }
        catch(Exception error) when(error.GetBaseException().HResult==unchecked((int)0x800A03EC)) {return false;}
    }

    string AdvancedValidation(Com cell,AdvancedStep step)
    {
        if (Measure(cell.Get("CountLarge"))!=1 || cell.Get("MergeCells") is not false ||
            cell.Get("HasFormula") is not false || cell.Get("HasArray") is not false)
            throw new InvalidOperationException("输入控件仅用于单个未合并、无公式的输入格。");
        if (Probe(()=>cell.Maybe("ListObject"))!=null || Probe(()=>cell.Maybe("PivotTable"))!=null)
            throw new InvalidOperationException("请在结构表和透视表以外设置输入控件。");
        var validation=cell.Object("Validation");
        bool existing=HasValidation(validation);
        bool list=step.Action=="list";
        var current=cell.Get("Value2");
        object? requested=list?(object?)step.Text:step.Number;
        object? desired=step.Expected!=null?requested:current??requested;
        bool SameValue(object? left,object? right) => left==null||right==null ? left==null&&right==null :
            list?Convert.ToString(left,CultureInfo.InvariantCulture)==Convert.ToString(right,CultureInfo.InvariantCulture):
                Math.Abs(Measure(left)-Measure(right))<1e-12;
        if (step.Expected!=null && !SameValue(current,step.Expected) && !SameValue(current,desired))
            throw new InvalidOperationException("当前输入与预期值不同，已停止覆盖。请重新读取此格。");
        string[] options=step.Items??[];
        if (list)
        {
            if (options.Length<2 || options.Length>64 ||
                options.Any(s=>string.IsNullOrWhiteSpace(s)||s.Any(char.IsControl)||
                    s.TrimStart()[0] is '=' or '+' or '-' or '@' or '\'' || s.IndexOfAny([',',';','"'])>=0))
                throw new ArgumentException("下拉选项只能使用单行文字，不能包含公式或分隔符。");
            if (string.Join(",",options).Length>255) throw new ArgumentException("下拉列表超过 255 字符。");
            if (desired!=null&&!options.Contains(Convert.ToString(desired,CultureInfo.InvariantCulture)))
                throw new InvalidOperationException("已有内容不在下拉候选中，请先核对输入值。未覆盖原值。");
        }
        else if (desired!=null && Measure(desired) is <0 or >1)
            throw new InvalidOperationException("原输入超出 0 至 1，未覆盖原值。");

        // Add/Modify operate on one cell and do not require a secondary
        // confirm argument: this exact batch was reviewed as a single call.
        if (list)
        {
            // Our IDispatch wrapper uses invariant Formula1 syntax. Excel may
            // return the regional list separator when reading the rule back.
            validation.Call(existing?"Modify":"Add",3,1,Type.Missing,string.Join(",",options),Type.Missing);
            validation.Set("InCellDropdown",true);
        }
        else
        {
            validation.Call(existing?"Modify":"Add",2,1,1,0.0,1.0);
            cell.Set("NumberFormat","0.00%");
        }
        validation.Set("ShowError",true);
        validation.Set("IgnoreBlank",false);
        if (!SameValue(current,desired))
        {
            if (!SameValue(cell.Get("Value2"),current) || cell.Get("HasFormula") is not false)
                throw new InvalidOperationException("校验时原值发生变化，请再次读取。");
            cell.Set("Value2",desired);
        }
        var check=cell.Object("Validation");
        RequireReadback(check.Int("Type")== (list?3:2) && check.Int("AlertStyle")==1 &&
            check.Get("ShowError") is true && check.Get("IgnoreBlank") is false,"验证类别和阻止提示");
        if (list)
        {
            string formula=check.Text("Formula1");
            RequireReadback(check.Get("InCellDropdown") is true &&
                (formula==string.Join(";",options)||formula==string.Join(",",options)),"下拉列表及选项");
        }
        else
        {
            static decimal Bound(Com item,string prop) =>
                decimal.Parse(item.Text(prop).TrimStart('='),NumberStyles.Float,CultureInfo.InvariantCulture);
            RequireReadback(check.Int("Operator")==1 && Bound(check,"Formula1")==0 && Bound(check,"Formula2")==1,"比例验证上下限");
        }
        var after=cell.Get("Value2");
        RequireReadback(cell.Get("HasFormula") is false && SameValue(after,desired) &&
            (desired==null||check.Get("Value") is true),"实际输入值");
        return list?$"已核对 {options.Length} 项下拉、输入值和验证规则。":"已核对 0% 至 100% 的输入范围和当前比例。";
    }

    // Excel can reorder a series when moving it between axis groups. Compare
    // the actual bindings before and after; only SERIES's final order may vary.
    sealed record AdvancedSeries(int Group,int Points,string Formula);
    Dictionary<string,AdvancedSeries> AxisBindings(Com chart)
    {
        var all=chart.Object("SeriesCollection");
        int count=all.Int("Count");
        if (count<1 || count>255 || chart.Object("FullSeriesCollection").Int("Count")!=count)
            throw new InvalidOperationException("请先确认所有系列都可见，再调整轴组。");
        var map=new Dictionary<string,AdvancedSeries>(StringComparer.OrdinalIgnoreCase);
        for (int i=1;i<=count;i++)
        {
            using var lease=scope.Batch();
            var series=all.Item(i);
            string name=series.Text("Name"),formula=series.Text("Formula");
            int last=formula.LastIndexOf(',');
            if (last<=0 || !formula.EndsWith(')') || formula.Contains("#REF!",StringComparison.OrdinalIgnoreCase) ||
                !int.TryParse(formula[(last+1)..^1],out _) || string.IsNullOrWhiteSpace(name) ||
                !map.TryAdd(name,new(series.Int("AxisGroup"),series.Object("Points").Int("Count"),formula[..last])))
                throw new InvalidOperationException("系列名重复或数据源异常，请核对图表来源。");
        }
        return map;
    }

    string ChangeAdvancedAxis(Com sheet,AdvancedStep step)
    {
        var chart=NamedChart(sheet,step.Chart!).Object("Chart");
        if (PivotName(chart)!=null) throw new InvalidOperationException("轴组调整要求普通图表。");
        var before=AxisBindings(chart);
        if (!before.TryGetValue(step.Series!,out var entry)) throw new ArgumentException("未找到指定系列，请重新选择图表。");
        int group=step.Axis=="secondary"?2:1;
        if (group!=entry.Group)
        {
            var all=chart.Object("SeriesCollection");
            bool changed=false;
            for (int index=1;index<=before.Count;index++)
            {
                var series=all.Item(index);
                if (!VisualSame(series.Text("Name"),step.Series)) continue;
                series.Set("AxisGroup",group);
                changed=true;
                break;
            }
            RequireReadback(changed,"图表系列");
        }
        var after=AxisBindings(chart);
        RequireReadback(before.Count==after.Count && chart.Get("HasAxis",2,group) is true,"系列数量和数值轴");
        foreach (var (key,value) in before)
        {
            var wanted=VisualSame(key,step.Series)?value with {Group=group}:value;
            RequireReadback(after.TryGetValue(key,out var actual)&&actual==wanted,"系列、轴组、公式引用及点数");
        }
        return $"{step.Series} 已核对 {entry.Points} 个点、{(group==2?"次轴":"主轴")}及引用，其他系列绑定未变。";
    }
}
