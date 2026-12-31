using System.IO.Compression;
using System.Xml.Linq;

internal sealed class OleSlideContent
{
    enum Role { Content, Preview, FrameBounds }
    sealed record Field(int? shapeId,string value,Role role);
    internal sealed record Change(string part,int? shapeId,string field,string kind,bool allowed);
    static readonly XNamespace P="http://schemas.openxmlformats.org/presentationml/2006/main";
    static readonly XNamespace D="http://schemas.openxmlformats.org/drawingml/2006/main";
    static readonly XNamespace P14="http://schemas.microsoft.com/office/powerpoint/2010/main";
    static readonly XNamespace MC="http://schemas.openxmlformats.org/markup-compatibility/2006";
    readonly Dictionary<string,Field> fields=new(StringComparer.Ordinal);

    internal OleSlideContent(XElement root,XElement source)
    {
        Walk(root,source,"/"+root.Name.LocalName,null,Role.Content);
    }

    static int? ShapeId(XElement node)
        =>(int?)node.Elements().Where(e=>e.Name.Namespace==P&&e.Name.LocalName.StartsWith("nv",StringComparison.Ordinal))
            .Select(e=>e.Element(P+"cNvPr")).FirstOrDefault(e=>e!=null)?.Attribute("id");

    static bool IsModId(XElement node)
        =>node.Name==P+"ext"&&node.Elements().Count()==1&&node.Element(P14+"modId")!=null;

    static Role ChildRole(XElement parent,XElement node,XElement source,Role current)
    {
        if(current==Role.Preview)return current;
        if(node.Ancestors().Contains(source)){
            if(parent.Name==P+"oleObj"&&node.Name==P+"pic")return Role.Preview;
            if((parent.Name==P+"nvPr"&&node.Name==P+"extLst"&&node.Elements().All(IsModId))||
                (parent.Name==P+"extLst"&&parent.Parent?.Name==P+"nvPr"&&IsModId(node)))return Role.Preview;
        }
        if(parent.Parent==source&&parent.Name==P+"xfrm"&&(node.Name==D+"off"||node.Name==D+"ext"))
            return Role.FrameBounds;
        return Role.Content;
    }

    void Walk(XElement node,XElement source,string path,int? shape,Role role)
    {
        fields.Add(path,new(shape,node.Name.ToString(),role==Role.FrameBounds?Role.Content:role));
        foreach(var attr in node.Attributes().Where(a=>!a.IsNamespaceDeclaration)){
            Role fieldRole=role==Role.FrameBounds?Role.Content:role;
            if(role==Role.FrameBounds&&attr.Name.Namespace==XNamespace.None&&
                ((node.Name==D+"off"&&attr.Name.LocalName is "x" or "y")||
                 (node.Name==D+"ext"&&attr.Name.LocalName is "cx" or "cy")))fieldRole=Role.FrameBounds;
            if(node.Name==P+"oleObj"&&node.Ancestors().Contains(source)&&attr.Name.Namespace==XNamespace.None&&
                attr.Name.LocalName is "imgW" or "imgH")fieldRole=Role.Preview;
            // Prefix declarations may shift between equivalent Office saves.
            string value=attr.Name==MC+"Ignorable"||(node.Name==MC+"Choice"&&attr.Name.LocalName=="Requires")
                ?string.Join(" ",attr.Value.Split(' ',StringSplitOptions.RemoveEmptyEntries)
                    .Select(prefix=>node.GetNamespaceOfPrefix(prefix)?.NamespaceName??prefix).Order(StringComparer.Ordinal))
                :attr.Value;
            fields.Add(path+"/@"+attr.Name,new(shape,value,fieldRole));
        }
        string content=string.Concat(node.Nodes().OfType<XText>().Where(t=>!node.HasElements||!string.IsNullOrWhiteSpace(t.Value)).Select(t=>t.Value));
        if(content.Length>0)fields.Add(path+"/#text",new(shape,content,role==Role.Preview?role:Role.Content));

        var counts=new Dictionary<string,int>(StringComparer.Ordinal);
        var order=new List<string>();
        foreach(var child in node.Elements()){
            int? childShape=ShapeId(child);
            string key=child.Name.LocalName+(childShape.HasValue?"#"+childShape:"");
            counts.TryGetValue(key,out int occurrence);
            counts[key]=occurrence+1;
            if(occurrence>0)key+="["+occurrence+"]";
            var kind=ChildRole(node,child,source,role);
            if(kind!=Role.Preview)order.Add(key);
            Walk(child,source,path+"/"+key,kind==Role.Preview?shape:childShape??shape,kind);
        }
        if(order.Count>0)fields.Add(path+"/$order",new(shape,string.Join("/",order),role==Role.Preview?role:Role.Content));
    }

    internal List<Change> Compare(string part,OleSlideContent later,bool liveFrameUnchanged)
    {
        var changes=new List<Change>();
        foreach(string path in fields.Keys.Union(later.fields.Keys,StringComparer.Ordinal).Order(StringComparer.Ordinal)){
            fields.TryGetValue(path,out var before);
            later.fields.TryGetValue(path,out var after);
            if(before==after)continue;
            var field=(before??after)!;
            Role role=before!=null&&after!=null&&before.role!=after.role?Role.Content:field.role;
            bool allowed=role==Role.Preview||(role==Role.FrameBounds&&before!=null&&after!=null&&liveFrameUnchanged);
            string label=role switch {Role.Preview=>"ole_preview",Role.FrameBounds=>"ole_frame_bounds",_=>"slide_content"};
            changes.Add(new(part,field.shapeId,path,label,allowed));
        }
        return changes;
    }
}

internal static partial class ChartPackage
{
    internal static (string Path,OleSlideContent Content)? AnchorOleSlide(ZipArchive zip,int page,int id)
    {
        var ppt=new Package(zip);
        try{
            var (slide,frame)=FindFrame(ppt,page,id);
            _=OlePart(ppt,page,id); // Confirm the expected native embedding and relationship.
            return (slide,new OleSlideContent(ppt.Xml(slide),frame));
        }catch(InvalidDataException){return null;}
    }
}
