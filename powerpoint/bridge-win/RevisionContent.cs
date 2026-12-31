using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Xml.Linq;

// Compare saved document content. Container timestamps and Office's save
// bookkeeping are independent of a user's edits to a presentation.
internal sealed class RevisionContent
{
    sealed record Part(string Content,string Payload,bool OlePreview=false);
    readonly Dictionary<string,Part> parts=new(StringComparer.Ordinal);
    (string Path,OleSlideContent Content)? anchorSlide;
    OleEditing.Frame? liveFrame;
    int sourceId;
    internal sealed record Difference(string[] changedParts,string[] bookkeepingParts,OleSlideContent.Change[] slideChanges);

    public static RevisionContent Read(string file,int page=0,int source=0,OleEditing.Frame? live=null)
    {
        using var stream=File.OpenRead(file);
        var content=new RevisionContent{liveFrame=live,sourceId=source};
        content.ReadPackage(stream,"",page,source);
        return content;
    }

    void ReadPackage(Stream stream,string prefix,int page=0,int source=0)
    {
        using var zip=new ZipArchive(stream,ZipArchiveMode.Read,leaveOpen:true);
        var olePreviews=source>0?ChartPackage.ExclusiveOlePreviews(zip,page,source):null;
        if(source>0)anchorSlide=ChartPackage.AnchorOleSlide(zip,page,source);
        foreach(var entry in zip.Entries){
            if(entry.Name.Length==0)continue;
            string name=entry.FullName;
            using var data=entry.Open();
            if(prefix.Length==0&&name.StartsWith("ppt/embeddings/",StringComparison.Ordinal)
                &&name.EndsWith(".xlsx",StringComparison.OrdinalIgnoreCase)){
                // Ignore the nested ZIP container too. Compare its worksheet,
                // style, formula, relationship and other actual parts.
                ReadPackage(data,name+"!/");
                continue;
            }
            string? normalized=NormalizeBookkeeping(name,data,out string? payload);
            var part=normalized!=null ? new Part(normalized,payload!) : DigestPart(data);
            if(name=="docProps/thumbnail.jpeg")part=part with{Content=""};
            if(olePreviews?.Contains(name)==true)part=part with{OlePreview=true};
            if(!parts.TryAdd(prefix+name,part))throw new InvalidDataException("候选快照包含重复的包部件。");
        }
    }

    static Part DigestPart(Stream data)
    {
        string digest=Convert.ToHexString(SHA256.HashData(data));
        return new(digest,digest);
    }

    static string? NormalizeBookkeeping(string name,Stream data,out string? payload)
    {
        payload=null;
        if(name is not ("docProps/core.xml" or "docProps/app.xml" or "ppt/viewProps.xml"))
            return null;
        var xml=XElement.Load(data);
        payload=Digest(xml);
        XNamespace ns=xml.Name.Namespace;
        if(name=="docProps/core.xml"){
            XNamespace terms="http://purl.org/dc/terms/";
            xml.Elements(terms+"modified").Remove();
            xml.Elements(ns+"lastPrinted").Remove();
            xml.Elements(ns+"lastModifiedBy").Remove();
            xml.Elements(ns+"revision").Remove();
        }else if(name=="docProps/app.xml"){
            xml.Elements(ns+"TotalTime").Remove();
        }else{
            xml.Attribute("lastView")?.Remove();
            xml.Descendants(ns+"cViewPr").Remove();
            xml.Descendants(ns+"restoredLeft").Remove();
            xml.Descendants(ns+"restoredTop").Remove();
        }
        return Digest(xml);
    }

    static string Digest(XElement element)=>Convert.ToHexString(SHA256.HashData(
        Encoding.UTF8.GetBytes(element.ToString(SaveOptions.DisableFormatting))));

    public Difference Compare(RevisionContent later)
    {
        var changed=new List<string>();
        var bookkeeping=new List<string>();
        var slideChanges=new List<OleSlideContent.Change>();
        bool captured=liveFrame!=null&&later.liveFrame!=null;
        bool sameLive=captured&&OleEditing.SameFrame(liveFrame!,later.liveFrame!,0.025);
        foreach(string name in parts.Keys.Union(later.parts.Keys).Order(StringComparer.Ordinal)){
            if(!parts.TryGetValue(name,out var before)||!later.parts.TryGetValue(name,out var after)){
                changed.Add(name);
                continue;
            }
            if(anchorSlide is { } first&&later.anchorSlide is { } second&&name==first.Path&&name==second.Path){
                var fields=first.Content.Compare(name,second.Content,sameLive);
                if(captured&&!sameLive)fields.Add(new(name,sourceId,"/liveFrame","live_ole_geometry",false));
                slideChanges.AddRange(fields);
                if(fields.Any(f=>!f.allowed))changed.Add(name);
                else if(before.Payload!=after.Payload)bookkeeping.Add(name);
                continue;
            }
            if(before.Content!=after.Content&&!(before.OlePreview&&after.OlePreview))changed.Add(name);
            else if(before.Payload!=after.Payload)bookkeeping.Add(name);
        }
        return new(changed.ToArray(),bookkeeping.ToArray(),slideChanges.ToArray());
    }
}
