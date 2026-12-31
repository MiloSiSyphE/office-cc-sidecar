using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json.Nodes;
using J=System.Text.Json.Nodes.JsonObject;

internal static class OleEditing
{
    internal sealed record Frame(float X,float Y,float W,float H);
    sealed record Watch(string Binding,int Page,int Id,Frame Frame,object?[][] Rows,object? Checkpoint);
    static Watch? current;
    static bool editing;
    static long sinceExcel;
    static bool excelFocused;
    static readonly OleFinishAttempts attempts=new();
    static State? state;
    internal static State? CurrentState=>state;
    internal static bool Monitoring=>current?.Binding is string binding&&binding==Office.BindingId;
    internal sealed record WindowInfo(bool anchorFound,bool? anchorInputEnabled,string foregroundKind,bool editOwned);
    internal sealed record State(string state,int slideId,int sourceId,int[] chartIds,string? message=null,WindowInfo? window=null);

    public static void Reset(){
        Session.DiscardExcelBaseline(current?.Checkpoint);
        current=null;editing=false;excelFocused=false;sinceExcel=0;
        attempts.Reset();
        Set(null);
    }
    static void Set(State? next){
        if(state?.state==next?.state&&state?.slideId==next?.slideId&&state?.sourceId==next?.sourceId&&
           state?.window==next?.window&&state?.message==next?.message&&
           (state==null||next==null||state.chartIds.SequenceEqual(next.chartIds)))return;
        state=next;
        Wire.Push("excel_state",next);
    }
    internal static bool SameFrame(Frame first,Frame second,double tolerance=0.25)=>
        Math.Abs(first.X-second.X)<=tolerance&&Math.Abs(first.Y-second.Y)<=tolerance&&
        Math.Abs(first.W-second.W)<=tolerance&&Math.Abs(first.H-second.H)<=tolerance;

    internal static Frame Position(object item){
        dynamic shape=item;
        return new((float)shape.Left,(float)shape.Top,(float)shape.Width,(float)shape.Height);
    }

    internal static void Tracking(int page,int id,object item,bool openedBySidecar){
        if(Office.Original||Office.BindingId==null)return;
        if(current is { } watch&&watch.Binding==Office.BindingId&&watch.Page==page&&watch.Id==id){
            if(openedBySidecar){
                Session.DiscardExcelBaseline(watch.Checkpoint);
                current=watch with{Checkpoint=null};
                editing=true;sinceExcel=Environment.TickCount64;
                attempts.Reset();
                Set(new("editing",page,id,[]));
            }
            return;
        }
        var source=Office.ReadOle(page,id);
        Session.DiscardExcelBaseline(current?.Checkpoint);
        // A tracked direct double-click can acquire a rollback point before
        // Excel opens. The explicit action uses the normal operation snapshot.
        current=new(Office.BindingId,page,id,Position(item),source.rows,
            openedBySidecar?null:Session.CaptureExcelBaseline());
        editing=openedBySidecar;excelFocused=false;sinceExcel=Environment.TickCount64;
        attempts.Reset();
        if(editing)Set(new("editing",page,id,[]));
    }

    [StructLayout(LayoutKind.Sequential)]
    struct GuiInfo{public uint size,flags;public IntPtr active,focus,capture,menu,move,caret;public int l,t,r,b;}
    [DllImport("user32.dll")]static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")]static extern uint GetWindowThreadProcessId(IntPtr w,IntPtr process);
    [DllImport("user32.dll",SetLastError=true)]static extern bool GetGUIThreadInfo(uint thread,ref GuiInfo info);
    [DllImport("user32.dll",CharSet=CharSet.Unicode)]static extern int GetClassName(IntPtr hwnd,StringBuilder name,int count);
    [DllImport("user32.dll",CharSet=CharSet.Unicode)]static extern IntPtr FindWindowEx(IntPtr parent,IntPtr previous,string className,string? caption);
    [DllImport("user32.dll",CharSet=CharSet.Unicode)]static extern int GetWindowText(IntPtr h,StringBuilder title,int count);
    [DllImport("user32.dll")]static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll")]static extern bool IsWindowEnabled(IntPtr h);
    [DllImport("user32.dll")]static extern IntPtr GetAncestor(IntPtr h,uint kind);
    [DllImport("user32.dll")]static extern IntPtr GetWindow(IntPtr h,uint command);
    const uint Root=2,Owner=4;

    internal static bool MatchesTitle(string title,string baseName){
        if(baseName.Length==0||!title.StartsWith(baseName,StringComparison.OrdinalIgnoreCase))return false;
        string suffix=title[baseName.Length..].TrimStart();
        if(suffix.StartsWith(".pptx",StringComparison.OrdinalIgnoreCase)
          ||suffix.StartsWith(".pptm",StringComparison.OrdinalIgnoreCase))suffix=suffix[5..].TrimStart();
        return suffix.Length==0||suffix.StartsWith("- ")||suffix.StartsWith("– ")
            ||suffix.StartsWith("— ")||suffix.StartsWith('[')||suffix.StartsWith(':');
    }
    static IntPtr AnchorWindow(string? path)
    {
        if(path==null)return IntPtr.Zero;
        string baseName=Path.GetFileNameWithoutExtension(path);
        var title=new StringBuilder(1024);
        IntPtr candidate=IntPtr.Zero,window=IntPtr.Zero;
        for(int i=0;i<512;i++){
            window=FindWindowEx(IntPtr.Zero,window,"PPTFrameClass",null);
            if(window==IntPtr.Zero)return candidate;
            if(!IsWindowVisible(window))continue;
            title.Clear();
            GetWindowText(window,title,title.Capacity);
            if(!MatchesTitle(title.ToString(),baseName))continue;
            if(candidate!=IntPtr.Zero)return IntPtr.Zero;
            candidate=window;
        }
        return IntPtr.Zero;
    }
    static string WindowClass(IntPtr h)
    {
        if(h==IntPtr.Zero)return "";
        var name=new StringBuilder(128);
        GetClassName(h,name,name.Capacity);
        return name.ToString();
    }
    static bool IsExcel(IntPtr h)=>WindowClass(h) is "XLMAIN" or "EXCEL7" or "EXCEL6" or "XLDESK";
    static bool BelongsTo(IntPtr handle,IntPtr anchor)
    {
        if(handle==IntPtr.Zero||anchor==IntPtr.Zero)return false;
        var window=GetAncestor(handle,Root);
        for(int i=0;i<16&&window!=IntPtr.Zero;i++){
            if(window==anchor)return true;
            window=GetWindow(window,Owner);
        }
        return false;
    }
    internal static WindowInfo WindowStatus()
    {
        if(!OperatingSystem.IsWindows())return new(false,null,"unavailable",false);
        var anchor=AnchorWindow(Office.BoundPath);
        bool found=anchor!=IntPtr.Zero;
        var front=GetForegroundWindow();
        var info=new GuiInfo{size=(uint)Marshal.SizeOf<GuiInfo>()};
        bool hasFocus=front!=IntPtr.Zero&&GetGUIThreadInfo(GetWindowThreadProcessId(front,IntPtr.Zero),ref info);
        bool ownedExcel=(IsExcel(front)&&BelongsTo(front,anchor))||
            (hasFocus&&IsExcel(info.focus)&&BelongsTo(info.focus,anchor));
        string kind=ownedExcel?"anchored_excel":front==anchor&&found?"anchor":
            WindowClass(front)=="#32770"?(BelongsTo(front,anchor)?"anchored_dialog":"other_dialog"):
            IsExcel(front)?"other_excel":"other";
        return new(found,found?IsWindowEnabled(anchor):null,kind,ownedExcel);
    }

    static State? WaitForCommit(Watch watch,WindowInfo window){
        if(window.anchorInputEnabled==false)
            return new("blocked",watch.Page,watch.Id,[],
                "锚定 PowerPoint 窗口当前禁止输入。请检查该文稿及 Excel 的对话框，恢复输入后再完成编辑。",window);
        if(window.editOwned)
            return new("editing",watch.Page,watch.Id,[],"请按 Enter 提交单元格，再单击幻灯片空白处退出 Excel。",window);
        if(!window.anchorFound)
            return new("busy",watch.Page,watch.Id,[],"暂时无法确认锚定窗口。请回到对应的 PowerPoint 文稿。",window);
        return null;
    }

    internal static void Poll(J? selection,WindowInfo? diagnostic=null){
        if(Office.Original||Office.BindingLost||Office.BindingId==null)return;
        if(current!=null&&current.Binding!=Office.BindingId)Reset();
        if(current is { } active){
            var window=diagnostic??WindowStatus();
            if(window.editOwned){
                if(!excelFocused)attempts.Reset();
                editing=true;
                sinceExcel=Environment.TickCount64;
            }
            excelFocused=window.editOwned;
            if(!attempts.Stopped){
                if((editing||window.anchorInputEnabled==false)&&WaitForCommit(active,window) is { } waiting){Set(waiting);return;}
                if(editing){
                    var now=Environment.TickCount64;
                    if(selection?.B("lost")!=true&&selection?["error"]==null&&now-sinceExcel>1000&&attempts.Ready(now))
                        Finish(interactive:false);
                    return;
                }
            }
        }
        if(selection?["shapes"] is JsonArray {Count:1} selected&&selected[0] is J sh&&sh.S("kind")=="Excel 表"){
            int page=selection.I("slideId"),id=sh.I("id");
            if(current?.Page==page&&current.Id==id){
                if(!editing&&!attempts.Stopped&&sh["w"]!=null&&sh["h"]!=null){
                    var frame=new Frame(sh.F("x",0),sh.F("y",0),sh.F("w",0),sh.F("h",0));
                    if(!SameFrame(current.Frame,frame))current=current with{Frame=frame};
                }
                return;
            }
            var obj=Office.OleShape(page,id);
            Tracking(page,id,obj,false);
            Set(Office.ExcelState(page,id));
        }
    }

    public static State? Finish(bool interactive=true){
        if(current==null||current.Binding!=Office.BindingId)return state;
        var watch=current;
        if(interactive)attempts.Reset();
        var window=WindowStatus();
        if(WaitForCommit(watch,window) is { } waiting){Set(waiting);return waiting;}
        bool wasEditing=editing;
        try{
            Office.RequireWritable();
            var live=Office.OleShape(watch.Page,watch.Id);
            var source=Office.ReadOle(watch.Page,watch.Id,snapshot:true);
            bool changed=!ChartPackage.SameCells(watch.Rows,source.rows);
            var actual=Position(live);
            bool moved=!SameFrame(watch.Frame,actual);
            if(changed||moved){
                Office.RestoreOlePresentation(watch.Page,watch.Id,watch.Frame,source);
                if(changed&&watch.Checkpoint!=null)Session.AcceptExcelBaseline(watch.Checkpoint);
            }
            Session.DiscardExcelBaseline(watch.Checkpoint);
            current=null;editing=false;excelFocused=false;
            attempts.Reset();
            var next=Office.ExcelState(watch.Page,watch.Id);
            if(!changed&&wasEditing)
                next=next with{message="工作簿未读到已提交的新值。请检查输入并按 Enter 提交。",window=window};
            Set(next);
            return next;
        }catch(Exception e) when(e is not (OperationCanceledException or OutOfMemoryException)){
            var cause=e.GetBaseException();
            bool transient=cause.HResult is unchecked((int)0x80010001) or unchecked((int)0x8001010A) or
                unchecked((int)0x800AC472) or unchecked((int)0x80070020) or unchecked((int)0x80070021);
            attempts.Failed(transient,Environment.TickCount64);
            Session.ExcelFinishFailure(watch.Page,watch.Id,e,interactive,attempts.Stopped);
            string message=attempts.Stopped
                ?e.Message+" 可在 PowerPoint 核对后点击「完成 Excel 编辑」重试。"
                :"Office 正在处理编辑，稍后会重试一次。";
            var failure=new State(attempts.Stopped?"finish_failed":"busy",watch.Page,watch.Id,[],message,window);
            Set(failure);
            return failure;
        }
    }
    internal static void PublishAfterSync(int page,int source){
        Session.DiscardExcelBaseline(current?.Checkpoint);
        current=null;editing=false;excelFocused=false;
        attempts.Reset();
        Set(Office.ExcelState(page,source));
    }
}
