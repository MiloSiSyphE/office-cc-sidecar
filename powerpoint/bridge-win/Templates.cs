using System.Runtime.InteropServices;
using J=System.Text.Json.Nodes.JsonObject;

// Only the local file picker can set a template path. MCP takes design, layout
// and slide numbers, never arbitrary paths. Original files are never edited.
internal static class Templates
{
    public static object Choose(string path){
        var catalog=WithSource(path,(src,_)=>List(src));
        Profile.Store(new J{{"templatePath",path},{"design",1},{"layout",1},{"useLayout",false}});
        return catalog;
    }
    static object WithSource(string path,Func<object,string,object> work){
        if(path=="")return work((object)Office.Doc(),"");
        string ext=Path.GetExtension(path).ToLowerInvariant();
        if(ext is not (".potx" or ".pptx")||!File.Exists(path))
            throw new Exception("参考文件不可用，请重新选择本地 .pptx 或 .potx。");
        string temp=Path.Combine(Path.GetTempPath(),"pptlive-template-"+Guid.NewGuid().ToString("N")+ext);
        dynamic? source=null;
        try{
            File.Copy(path,temp);
            File.SetAttributes(temp,FileAttributes.Normal);
            source=Office.App().Presentations.Open(temp,-1,0,0);
            return work((object)source,temp);
        }finally{
            if(source!=null){try{source.Close();}catch(COMException){}}
            try{File.Delete(temp);}catch(IOException){}
        }
    }
    internal static object List(object src){
        dynamic source=src;var layouts=new List<object>();var pages=new List<object>();
        for(int i=1;i<=(int)source.Designs.Count;i++){
            dynamic design=source.Designs[i],available=design.SlideMaster.CustomLayouts;
            for(int j=1;j<=(int)available.Count;j++){
                dynamic l=available[j];
                layouts.Add(new{design=i,layout=j,master=(string)design.Name,name=(string)l.Name});
            }
        }
        for(int i=1;i<=(int)source.Slides.Count;i++){
            dynamic s=source.Slides[i];
            var info=Wire.Obj(Office.SlideInfo((object)s));
            pages.Add(new{page=i,title=info.S("title"),layout=(string)s.CustomLayout.Name,objects=info.I("count")});
        }
        return new{layouts,pages,width=(float)source.PageSetup.SlideWidth,height=(float)source.PageSetup.SlideHeight};
    }
    public static object Run(string op,object doc,object current,J args){
        return WithSource(Profile.TemplatePath,(o,path)=>Use(op,doc,current,args,o,path));
    }
    internal static object Use(string op,object doc,object current,J a,object o,string path){
        if(op=="template_read")return List(o);
        dynamic d=doc,s=current,source=o;
        if(op=="template_deck"){
            if(path==""||!a.B("confirmed"))throw new Exception("请先选择外部模板并确认应用到整个副本。");
            d.ApplyTemplate(path);
            return new{slides=(int)d.Slides.Count};
        }
        bool external=path.Length>0;
        int page=a.I("page",1),at=a.I("index",(int)s.SlideIndex+1);
        int master=a.I("design",Profile.Values.I("design",1)),layout=a.I("layout",Profile.Values.I("layout",1));
        dynamic? pageSource=null;
        if(op=="template_reuse"){
            if(page<1||page>(int)source.Slides.Count)throw new ArgumentException("参考页码无效。");
            pageSource=source.Slides[page];
            master=(int)pageSource.Design.Index;
            layout=(int)pageSource.CustomLayout.Index;
        }
        if(master<1||master>(int)source.Designs.Count)throw new ArgumentException("请重新选择母版。");
        dynamic original=source.Designs[master];
        if(layout<1||layout>(int)original.SlideMaster.CustomLayouts.Count)throw new ArgumentException("该母版中没有指定版式。");
        if(op!="template_apply"&&(at<1||at>(int)d.Slides.Count+1))throw new ArgumentException("插入位置超出页数。");
        dynamic selected=original;
        if(external){
            // Reuse a master previously imported from this file version.
            var f=new FileInfo(Profile.TemplatePath);
            string stem=Path.GetFileNameWithoutExtension(f.Name);
            string key=stem[..Math.Min(stem.Length,48)]+" · Live "+master+"-"+f.LastWriteTimeUtc.Ticks;
            bool found=false;
            for(int i=1;i<=(int)d.Designs.Count;i++){
                dynamic existing=d.Designs[i];
                if((string)existing.Name==key){selected=existing;found=true;break;}
            }
            if(!found){selected=d.Designs.Clone(original,-1);selected.Name=key;}
        }
        dynamic format=selected.SlideMaster.CustomLayouts[layout];
        dynamic result;
        if(op=="template_add"){
            result=d.Slides.AddSlide(at,format);
            if(a.S("title")!=""){
                dynamic title=result.Shapes.HasTitle!=0?result.Shapes.Title:result.Shapes.AddTextbox(1,36,24,(float)d.PageSetup.SlideWidth-72,54);
                title.TextFrame.TextRange.Text=a.S("title");
            }
        }else if(op=="template_reuse"){
            if(external){
                int inserted=(int)d.Slides.InsertFromFile(path,at-1,page,page);
                if(inserted!=1)throw new Exception("PowerPoint 未能导入该页。");
                result=d.Slides[at];
                result.Design=selected;result.CustomLayout=format;
            }else{
                result=pageSource!.Duplicate()[1];result.MoveTo(at);
            }
        }else if(op=="template_apply"){
            result=s;result.Design=selected;result.CustomLayout=format;
        }else throw new ArgumentException("未知模板操作。");
        Office.Window(doc).View.GotoSlide((int)result.SlideIndex);
        return Office.SlideInfo((object)result);
    }
}
