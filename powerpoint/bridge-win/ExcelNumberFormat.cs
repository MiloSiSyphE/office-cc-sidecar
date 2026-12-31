using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;

internal sealed record ExcelNumberFormat(int id,string? code=null)
{
    public static readonly ExcelNumberFormat General=new(0);
    public static readonly ExcelNumberFormat Percent=new(10);

    public bool Equivalent(ExcelNumberFormat other)
        =>code!=null||other.code!=null
            ?Pattern()==other.Pattern() : id==other.id;

    string? Pattern()=>code??id switch{
        1=>"0",2=>"0.00",3=>"#,##0",4=>"#,##0.00",
        5=>"$#,##0;($#,##0)",6=>"$#,##0;($#,##0)",
        7=>"$#,##0.00;($#,##0.00)",8=>"$#,##0.00;($#,##0.00)",
        9=>"0%",10=>"0.00%",11=>"0.00E+00",
        37 or 38=>"#,##0;(#,##0)",39 or 40=>"#,##0.00;(#,##0.00)",
        41 or 42=>"#,##0;(#,##0)",43 or 44=>"#,##0.00;(#,##0.00)",
        48=>"##0.0E+0",_=>null
    };

    internal string? Display(double value)
    {
        string? pattern=Pattern();
        if(pattern==null)return null;
        // Excel's color, locale and spacing directives have no numeric
        // effect. Keep the exact original code in the workbook styles.
        string mask=Regex.Replace(pattern,@"""[^""]*""|\\.|\[\$(?<currency>[^\]-]*)(?:-[0-9A-Fa-f]+)?\]|\[(?<directive>[^\]]+)\]",
            m=>m.Groups["currency"].Success?"\""+m.Groups["currency"].Value+"\"":
                m.Groups["directive"].Success?"":m.Value);
        mask=Regex.Replace(mask,@"""[^""]*""|\\.|(?<space>[_*].)",m=>m.Groups["space"].Success?"":m.Value);
        if(!Regex.IsMatch(mask,@"[0#]")||Regex.IsMatch(pattern,@"\[(?:[<>=])"))return null;
        try{return value.ToString(mask,CultureInfo.InvariantCulture);}
        catch(FormatException){return null;}
    }
}

internal static partial class ChartPackage
{
    static ExcelNumberFormat[] NumberFormats(Package book)
    {
        string? part=book.OptionalPart(Wb,"styles");
        if(part==null)return [];
        var styles=book.Xml(part);
        var baseStyles=styles.Element(S+"cellStyleXfs")?.Elements(S+"xf").ToArray()??[];
        var codes=styles.Element(S+"numFmts")?.Elements(S+"numFmt").ToDictionary(
            x=>(int)x.Attribute("numFmtId")!,x=>(string)x.Attribute("formatCode")!)??new();
        return styles.Element(S+"cellXfs")?.Elements(S+"xf").Select(x=>{
            int id=(int?)x.Attribute("numFmtId")??0;
            string? apply=(string?)x.Attribute("applyNumberFormat");
            if((apply is "0" or "false" || (apply==null&&id==0))
                &&(int?)x.Attribute("xfId") is int parent&&(uint)parent<baseStyles.Length)
                id=(int?)baseStyles[parent].Attribute("numFmtId")??0;
            return new ExcelNumberFormat(id,codes.GetValueOrDefault(id));
        }).ToArray()??[];
    }

    static ExcelNumberFormat CellNumberFormat(XElement cell,ExcelNumberFormat[] styles)
    {
        int index=(int?)cell.Attribute("s")??0;
        return (uint)index<styles.Length?styles[index]:ExcelNumberFormat.General;
    }
}
