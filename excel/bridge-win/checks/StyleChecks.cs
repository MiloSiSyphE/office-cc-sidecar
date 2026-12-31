using ExcelLive;
using System.Text.Json;

internal static class StyleChecks
{
    public static void Run()
    {
        var format = Tool.All.Single(t => t.Name == "format_range");
        var chart = Tool.All.Single(t => t.Name == "modify_chart");
        int count = 0;

        void Require(bool ok, string purpose)
        {
            if (!ok) throw new Exception($"Style check failed: {purpose}");
            count++;
        }
        void Invalid(Tool spec, object input)
        {
            try { spec.Validate(JsonSerializer.SerializeToElement(input)); }
            catch (ArgumentException) { count++; return; }
            throw new Exception($"Accepted invalid {spec.Name}: {JsonSerializer.Serialize(input)}");
        }
        RangeStyle Plan(object input)
        {
            var args = JsonSerializer.SerializeToElement(input);
            format.Validate(args);
            return new RangeStyle(args);
        }
        var head = Plan(new {
            sheet="周报", range="A1:D1", font_name="微软雅黑", font_size=11.5,
            font_italic=false, font_bold=true,font_color_hex="#FFFFFF", bg_color_hex="#0F5D52",
            border="bottom",border_color_hex="#aabbcc", horizontal_align="center", vertical_align="top",
            autofit="both",wrap_text=true
        });
        Require(head.Background == 0x525D0F && head.BorderColor == 0xCCBBAA, "color byte order");
        Require(head.Borders.SequenceEqual([9]), "bottom only");
        Require(head.Range.SequenceEqual([("HorizontalAlignment",-4108),("VerticalAlignment",-4160),("WrapText",true)]), "alignment, soft wrap");
        Require(head.Font.SequenceEqual([("Name","微软雅黑"),("Size",11.5),("Color",0xFFFFFF),("Bold",true),("Italic",false)]), "typography");
        Require(head.Fit.SequenceEqual(["Columns","Rows"]), "column widths before line heights");
        var cash = Plan(new {sheet="周报",range="B2:D13",number_format="#,##0.00;[Red](#,##0.00);–"});
        Require(cash.Range.Count == 1 && cash.Range.Single().Member == "NumberFormat"
            && cash.Background == null && cash.BorderColor == null && cash.Borders.Count + cash.Fit.Count + cash.Font.Count == 0, "number-only patch");
        var clearFlag = Plan(new {sheet="A", range="A1",font_bold=false,wrap_text=false});
        Require(clearFlag.Range.Single().Value is false && clearFlag.Font.Single().Value is false, "explicit off stays off");
        foreach (var (address, edges) in new (string,int[])[] {
            ("A1", [7,8,9,10]),("A1:D1",[7,8,9,10,11]),("B1:B5",[7,8,9,10,12]),("A1:G8",[7,8,9,10,11,12]) })
            Require(Plan(new {sheet="S", range=address,border="grid"}).Borders.SequenceEqual(edges),address);
        Require(Plan(new {sheet="S",range="A1:G8",border="outline"}).Borders.SequenceEqual([7,8,9,10]), "no inner edges");
        foreach (string hex in new[]{"#ffffff","#001100","#03598e","#112233"})
            Require(Cells.HexColor(Cells.OleColor(hex))==hex.ToUpperInvariant(),hex);
        Invalid(format, new {sheet="S",range="A1"});
        Invalid(format, new {sheet="S",range="A1",font_size=401});
        Invalid(format, new {sheet="S",range="A1",font_size=0});
        Invalid(format, new {sheet="S",range="A1",font_name="some\nfont"});
        Invalid(format, new {sheet="S",range="A1",number_format="=1+1"});
        Invalid(format, new {sheet="S",range="A1",font_color_hex="orange",font_bold=true});
        Invalid(format, new {sheet="S",range="A1",border_color_hex="#555555"});
        Invalid(format, new {sheet="S",range="A1",horizontal_align="bottom"});
        Invalid(format, new {sheet="S",range="B1:A1",autofit="columns"});
        Invalid(format, new {sheet="S",range="A1",vertical_align="right"});
        Invalid(format, new {sheet="S",range="A1",autofit="used_range"});
        Invalid(format, new {sheet="S",range="A1",wrap_text="false"});
        Invalid(format, new {sheet="S",range="A1",border="diagonal"});
        Invalid(format, new {sheet="S",range="A1",font_size=12,value="overwrite"});
        Invalid(chart, new {sheet="S",chart_name="C",series_color_hex="#000000"});
        Invalid(chart, new {sheet="S",chart_name="C",series_color_hex="#000000",series_index=0});
        Invalid(chart, new {sheet="S",chart_name="C",series_color_hex="#0",series_index=1});
        chart.Validate(JsonSerializer.SerializeToElement(new {sheet="S",chart_name="C",series_index=1,series_name="净成交额",series_color_hex="#0F5D52"}));
        foreach(var (type,id) in VisualRules.Types)
            Require(VisualRules.SeriesLayer(id) == (type switch
            {
                "line" or "line_markers" => "Line", "pie" or "doughnut" => null, _ => "Fill"
            }), type);
        Require(VisualRules.SeriesLayer(null) == null && VisualRules.SeriesLayer(-1) == null, "no fallback layer");
        Console.WriteLine($"{count} range and chart style checks passed.");
    }
}
