using System.Globalization;
using System.Text;
using System.Xml.Linq;

internal sealed class OleSheetPreview
{
    internal sealed record Cell(float X,float Y,float W,float H,string Text,bool Header,bool Number,int Row);
    const float Padding=7,FontSize=11,HeaderHeight=25,RowHeight=22,MinColumn=52;
    static readonly CultureInfo Inv=CultureInfo.InvariantCulture;
    static readonly XNamespace S="http://www.w3.org/2000/svg";
    internal const string White="#ffffff", Navy="#21496a", Stripe="#f2f6f8", Grid="#dce6eb", Ink="#213c50";
    internal readonly Cell[] Cells;
    internal readonly string? Status;
    internal readonly float Width,Height;
    readonly float tableBottom;

    internal static OleEditing.Frame Fit(ExcelGrid grid,OleEditing.Frame area)
    {
        float width=Math.Max(1,area.W);
        float height=Math.Min(area.H,2*Padding+HeaderHeight+RowHeight*Math.Min(grid.Rows-1,13)
            +(grid.Rows>14||grid.Cols>Columns(width)?17:0));
        return area with{Y=area.Y+(area.H-height)/2,H=height};
    }

    static int Columns(float width)=>Math.Clamp((int)((width-2*Padding)/MinColumn),1,8);

    internal OleSheetPreview(ExcelGrid grid,OleEditing.Frame frame)
    {
        Width=Math.Max(1,frame.W);
        Height=Math.Max(1,frame.H);
        int cols=Math.Min(grid.Cols,Columns(Width));
        int visibleRows=Math.Clamp(1+(int)((Height-2*Padding-HeaderHeight)/RowHeight),1,14);
        if(grid.Rows>visibleRows||grid.Cols>cols)
            visibleRows=Math.Clamp(1+(int)((Height-2*Padding-HeaderHeight-17)/RowHeight),1,14);
        int rows=Math.Min(grid.Rows,visibleRows);
        if(rows!=grid.Rows||cols!=grid.Cols)Status=$"预览 {rows}/{grid.Rows} 行 · {cols}/{grid.Cols} 列";
        float margin=Math.Min(Padding,Width/10);
        float available=Width-2*margin;
        var widths=new float[cols];
        var formatted=new string[rows,cols];
        for(int c=0;c<cols;c++){
            for(int r=0;r<rows;r++){
                object? value=grid.Cells[r,c];
                string display=value is double n?grid.NumberFormat(r,c)?.Display(n)??n.ToString("G15",Inv)
                    :Convert.ToString(value,Inv)??"";
                // Worksheet values may contain line breaks. This preview is
                // single-line per cell, while the workbook keeps its values.
                display=string.Join(" ",display.Split(['\r','\n','\t'],StringSplitOptions.RemoveEmptyEntries));
                formatted[r,c]=display;
                widths[c]=Math.Max(widths[c],Math.Clamp(TextWidth(display)+2*Padding,MinColumn,156));
            }
        }
        float minimum=Math.Min(MinColumn,available/cols);
        float excess=widths.Sum(w=>w-minimum);
        var cells=new List<Cell>(rows*cols);
        float tableHeight=HeaderHeight+RowHeight*(rows-1);
        float x=margin, y=Math.Max(Math.Min(Padding,Height/10),(Height-tableHeight-(Status==null?0:17))/2);
        for(int r=0;r<rows;r++){
            float h=r==0?HeaderHeight:RowHeight;
            x=margin;
            for(int c=0;c<cols;c++){
                float w=c==cols-1?Width-margin-x:excess<=0?available/cols
                    :minimum+(available-minimum*cols)*(widths[c]-minimum)/excess;
                string text=Trim(formatted[r,c],w-2*Padding);
                cells.Add(new(x,y,w,h,text,r==0,r>0&&grid.Cells[r,c] is double,r));
                x+=w;
            }
            y+=h;
        }
        tableBottom=y;
        Cells=cells.ToArray();
    }

    static float RuneWidth(Rune rune)=>rune.Value switch {
        >=0x2E80=>FontSize,
        'i' or 'l' or 'I' or ' ' or ',' or '.'=>FontSize*.34f,
        'W' or 'M' or '@'=>FontSize*.88f,
        _=>FontSize*.61f
    };
    static float TextWidth(string s)=>s.EnumerateRunes().Sum(RuneWidth);
    static string Trim(string text,float width)
    {
        if(TextWidth(text)<=width)return text;
        if(width<FontSize)return "";
        var result=new StringBuilder();
        float remaining=width-FontSize;
        foreach(var rune in text.EnumerateRunes()){
            remaining-=RuneWidth(rune);
            if(remaining<0)break;
            result.Append(rune);
        }
        return result.Append('…').ToString();
    }

    static string N(float pt)=>pt.ToString("0.###",Inv);
    internal static string Background(Cell cell)=>cell.Header?Navy:cell.Row%2==0?Stripe:White;
    static float TextX(Cell cell)=>cell.Number?cell.X+cell.W-Padding:cell.X+Padding;
    static float TextY(Cell cell)=>cell.Y+(cell.H-FontSize)/2;
    internal byte[] Svg()
    {
        var svg=new XElement(S+"svg",new XAttribute("viewBox",$"0 0 {N(Width)} {N(Height)}"),
            new XAttribute("width",N(Width)),new XAttribute("height",N(Height)),new XAttribute("preserveAspectRatio","xMidYMid meet"));
        foreach(var cell in Cells){
            svg.Add(new XElement(S+"rect",new XAttribute("x",N(cell.X)),new XAttribute("y",N(cell.Y)),
                new XAttribute("width",N(cell.W)),new XAttribute("height",N(cell.H)),
                new XAttribute("fill",Background(cell)),new XAttribute("stroke",cell.Header?Navy:Grid),
                new XAttribute("stroke-width","0.65")));
            svg.Add(Text(cell.Text,TextX(cell),TextY(cell)+FontSize*.84f,cell.Header,cell.Number));
        }
        if(Status is { } status)svg.Add(Text(status,Padding,tableBottom+13,false,false));
        return Encoding.UTF8.GetBytes(svg.ToString(SaveOptions.DisableFormatting));
    }

    static XElement Text(string value,float x,float y,bool header,bool right)=>new(S+"text",
        new XAttribute("x",N(x)),new XAttribute("y",N(y)),new XAttribute("font-size",N(FontSize)),
        new XAttribute("font-family","Segoe UI, Microsoft YaHei, sans-serif"),
        new XAttribute("font-weight",header?600:400),new XAttribute("text-anchor",right?"end":"start"),
        new XAttribute("fill",header?White:Ink),value);

    // Some Office saves replace or omit the SVG extension. Supply the same
    // formatted, vector preview in the classic Office OLE image relationship.
    internal byte[] Emf()
    {
        using var records=new MemoryStream();
        using var writer=new BinaryWriter(records,Encoding.Unicode,leaveOpen:true);
        int count=1;
        static int Px(float pt)=>(int)Math.Round(pt*4);
        void Record(int type,int size,Action payload){
            long start=records.Position;
            writer.Write(type);writer.Write(size);payload();
            if(records.Position!=start+size)throw new InvalidDataException("Invalid EMF record length.");
            count++;
        }
        void IntRecord(int type,int value)=>Record(type,12,()=>writer.Write(value));
        static int Color(string hex){
            int rgb=int.Parse(hex.AsSpan(1),NumberStyles.HexNumber,Inv);
            return ((rgb&255)<<16)|(rgb&0xFF00)|(rgb>>16);
        }
        void Brush(int handle,string fill)=>Record(39,24,()=>{
            writer.Write(handle);writer.Write(0);writer.Write(Color(fill));writer.Write(0);
        });
        void Font(int handle,bool header)=>Record(82,368,()=>{
            writer.Write(handle);
            writer.Write(-Px(FontSize));writer.Write(0);writer.Write(0);writer.Write(0);writer.Write(header?600:400);
            writer.Write(0x01000000);writer.Write(0); // DEFAULT_CHARSET and default font precision.
            byte[] face=Encoding.Unicode.GetBytes("Segoe UI");
            writer.Write(face);writer.Write(new byte[64-face.Length]);
            writer.Write(new byte[264]);
        });
        void Bounds(float x,float y,float w,float h){
            writer.Write(Px(x));writer.Write(Px(y));writer.Write(Px(x+w));writer.Write(Px(y+h));
        }
        void Rectangle(float x,float y,float w,float h)=>Record(43,24,()=>Bounds(x,y,w,h));
        void Label(string value,float x,float y,bool header,bool right){
            if(value.Length==0)return;
            IntRecord(37,header?2:1);IntRecord(24,Color(header?White:Ink));IntRecord(22,right?2:0);
            byte[] text=Encoding.Unicode.GetBytes(value);
            int pad=(4-text.Length%4)%4;
            Record(84,76+text.Length+pad,()=>{
                Bounds(0,0,Width,Height);writer.Write(1);writer.Write(1f);writer.Write(1f);
                writer.Write(Px(x));writer.Write(Px(y));writer.Write(value.Length);writer.Write(76);
                writer.Write(0);Bounds(0,0,Width,Height);writer.Write(0);
                writer.Write(text);writer.Write(new byte[pad]);
            });
        }
        IntRecord(18,1); // Transparent text background.
        IntRecord(37,unchecked((int)0x80000008)); // Stock NULL_PEN.
        Font(1,false);Font(2,true);
        Brush(3,White);Brush(4,Navy);Brush(5,Stripe);Brush(6,Grid);
        foreach(var cell in Cells){
            IntRecord(37,cell.Header?4:6);
            Rectangle(cell.X,cell.Y,cell.W,cell.H);
            if(!cell.Header){
                IntRecord(37,cell.Row%2==0?5:3);
                Rectangle(cell.X+.25f,cell.Y+.25f,Math.Max(0,cell.W-.5f),cell.H-.5f);
            }
            Label(cell.Text,TextX(cell),TextY(cell),cell.Header,cell.Number);
        }
        if(Status is { } status)Label(status,Padding,tableBottom+3,false,false);
        Record(14,20,()=>{writer.Write(0);writer.Write(0);writer.Write(20);});
        writer.Flush();

        using var result=new MemoryStream();
        using var headerWriter=new BinaryWriter(result,Encoding.Unicode,leaveOpen:true);
        headerWriter.Write(1);headerWriter.Write(108);
        headerWriter.Write(0);headerWriter.Write(0);headerWriter.Write(Px(Width));headerWriter.Write(Px(Height));
        headerWriter.Write(0);headerWriter.Write(0);
        headerWriter.Write((int)Math.Round(Width*2540/72));headerWriter.Write((int)Math.Round(Height*2540/72));
        headerWriter.Write(0x464D4520);headerWriter.Write(0x10000);headerWriter.Write(108+checked((int)records.Length));headerWriter.Write(count);
        headerWriter.Write((ushort)7);headerWriter.Write((ushort)0);
        for(int i=0;i<3;i++)headerWriter.Write(0);
        headerWriter.Write(2880);headerWriter.Write(2880);headerWriter.Write(254);headerWriter.Write(254);
        for(int i=0;i<3;i++)headerWriter.Write(0);
        headerWriter.Write(254000);headerWriter.Write(254000);
        headerWriter.Flush();
        records.WriteTo(result);
        return result.ToArray();
    }
}
