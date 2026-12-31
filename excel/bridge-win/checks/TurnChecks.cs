using ExcelLive;
using System.Text.Json;

internal static class TurnChecks
{
    static int checks;
    static void Check(bool test,string label)
    {
        if (!test) throw new Exception(label);
        checks++;
    }
    static void Reject(Action action,string label)
    {
        try { action(); }
        catch (Exception error) when (error is InvalidOperationException or IOException or UnauthorizedAccessException)
        { checks++; return; }
        throw new Exception(label);
    }
    static Tool ToolFor(string name) => Tool.All.Single(t=>t.Name==name);
    static JsonElement Args(object input) => JsonSerializer.SerializeToElement(input);
    static JsonElement[] Entries(string folder) => File.ReadAllLines(Path.Combine(folder,"journal.jsonl"))
        .Select(s=>JsonSerializer.Deserialize<JsonElement>(s)).ToArray();

    internal static void Run()
    {
        var temp=Directory.CreateTempSubdirectory("turn-tests-");
        try { Run(temp.FullName); }
        finally { temp.Delete(true); }
        Console.WriteLine($"{checks} turn snapshot and journal checks passed.");
    }

    static void Run(string root)
    {
        string pointer=Path.Combine(root,"current.txt");
        string Turn(int id)
        {
            string folder=Directory.CreateDirectory(Path.Combine(root,id.ToString())).FullName;
            File.WriteAllText(pointer,id.ToString());
            return folder;
        }
        var book=new WorkbookIdentity(101,112,"secret-file.xlsx",@"C:\private\secret-file.xlsx",51);
        var live=book;
        var read=ToolFor("read_range");
        var write=ToolFor("write_range");
        var area=Args(new {sheet="销售",range="$a$2:B3"});
        var data=Args(new {sheet="销售",start_cell="C2",values=new[]{new[]{"=secret_value()","secret-text"},new[]{"123","456"}}});
        int saved=0,executed=0;
        string content="prior unsaved edits";
        void Save(string file) { saved++; File.WriteAllText(file,content); }
        object Edit() { executed++;content="after tool"; return true; }
        string first=Turn(1);
        string before=Path.Combine(first,"before.xlsx");
        var journal=new TurnJournal(root);
        journal.Run(read,area,book,()=>live,Save,()=>true);
        Check(saved==0 && !File.Exists(before),"read-only does not create snapshot");
        journal.Run(write,data,book,()=>live,Save,Edit);
        Check(saved==1 && executed==1 && File.ReadAllText(before)=="prior unsaved edits","capture live workbook before write");
        new TurnJournal(root).Run(write,data,book,()=>live,Save,Edit);
        Check(saved==1 && executed==2 && File.ReadAllText(before)=="prior unsaved edits","restart reuses original backup");
        Reject(()=>journal.Run(ToolFor("vba_upsert_module"),Args(new {module_name="secret",code="secret-code"}),
            book,()=>live,Save,()=>throw new InvalidOperationException("secret-error")),"propagate tool failure");
        var rows=Entries(first);
        Check(rows.Length==8 && rows.Select((row,i)=>row.GetProperty("seq").GetInt32()==i+1).All(v=>v),"monotonic journal");
        Check(rows[0].GetProperty("range").GetString()=="A2:B3" && !rows[0].GetProperty("mutating").GetBoolean(),"read shape");
        Check(rows[2].GetProperty("range").GetString()=="C2:D3" && rows[2].GetProperty("sheet").GetString()=="销售","write dimensions");
        Check(rows[2].GetProperty("phase").GetString()=="started" && rows[3].GetProperty("phase").GetString()=="succeeded" &&
            rows[3].GetProperty("callSeq").GetInt32()==3,"join lifecycle");
        Check(rows[7].GetProperty("phase").GetString()=="failed" && rows[7].GetProperty("risk").GetString()=="high","failed VBA classified");
        Check(rows[7].GetProperty("stage").GetString()=="execute" &&
            rows[7].GetProperty("hresult").GetInt32()==new InvalidOperationException().HResult,"diagnostic failure stage and HRESULT");
        Check(!File.ReadAllText(Path.Combine(first,"journal.jsonl")).Contains("secret") &&
            !File.ReadAllText(Path.Combine(first,"binding.id")).Contains("secret"),"no paths, formulas, values, code or errors");

        foreach (var other in new[]{book with {Window=222},book with {Pid=113},book with {Name="other.xlsx"},
            book with {FullName=@"C:\other\secret-file.xlsx"}})
        {
            Reject(()=>TurnJournal.RequireBinding(first,other),"mismatching recovery identity");
            Reject(()=>journal.Run(write,data,other,()=>other,Save,Edit),"mismatching identity blocks tool");
        }
        Check(executed==2 && Entries(first).Length==8,"no execution or attribution to another workbook");
        File.WriteAllText(before,"changed");
        Reject(()=>journal.Run(write,data,book,()=>book,Save,Edit),"do not reuse changed snapshot");
        Check(Entries(first)[^1].GetProperty("stage").GetString()=="snapshot","classify snapshot failure");
        File.Delete(before);
        Reject(()=>journal.Run(write,data,book,()=>book,Save,Edit),"do not recreate lost snapshot");
        Check(executed==2 && saved==1,"missing backup blocks tool");

        string next=Turn(2);
        var second=new TurnJournal(root);
        Reject(()=>journal.Run(write,data,book,()=>book,Save,Edit),"previous turn no longer current");
        Reject(()=>second.Run(write,data,book,()=>book,file=>File.WriteAllText(file,""),Edit),"empty snapshot");
        Reject(()=>second.Run(write,data,book,()=>book,file=>{
            File.WriteAllText(file,"partial");throw new IOException("secret-error");
        },Edit),"copy failed");
        Reject(()=>second.Run(write,data,book,()=>live,file=>{
            File.WriteAllText(file,"stale");live=book with {Window=1};
        },Edit),"Excel switched during save");
        live=book;
        Check(executed==2 && !Directory.EnumerateFiles(next,"*.xlsx").Any(),"no partial files and no writes");
        Check(Entries(next).Where((_,i)=>i%2==1).All(row=>row.GetProperty("phase").GetString()=="failed"),"blocked attempts recorded");
        second.Run(write,data,book,()=>book,Save,Edit);
        Check(File.ReadAllText(Path.Combine(next,"before.xlsx"))=="after tool" && saved==2,"new turn takes new baseline");

        string checkpoint=Path.Combine(root,"safety-1");
        TurnJournal.RequireBinding(next,book);
        var savedPath=TurnJournal.Save(checkpoint,book,()=>book,Save);
        Check(savedPath==checkpoint+".xlsx" && File.ReadAllText(savedPath)==content,"correct file extension");
        Reject(()=>TurnJournal.Save(checkpoint,book,()=>book,Save),"never replace checkpoint");
        Reject(()=>TurnJournal.Save(Path.Combine(root,"bad:stream"),book,()=>book,Save),"no stream syntax");
        Reject(()=>TurnJournal.Save("relative",book,()=>book,Save),"only absolute destinations");
        Reject(()=>TurnJournal.Save(Path.Combine(root,".xlsx"),book,()=>book,Save),"no supplied extension");
        foreach(var (ext,format) in new[]{(".xlsm",52),(".xlsb",50),(".xls",56),(".xlsx",61)})
        {
            var original=book with {Name="data"+ext,FullName="data"+ext,Format=format};
            var path=TurnJournal.Save(Path.Combine(root,"safety-"+format),original,()=>original,Save);
            Check(Path.GetExtension(path)==ext,"preserve original format");
        }
        Reject(()=>{var _=(book with {Format=52}).Extension;},"refuse format mismatch");
        foreach(var invalid in new[]{"0","-2","../1","2/../1"," 1","01","1\r\n2","", "2\n\n"})
        {
            File.WriteAllText(pointer,invalid);
            Reject(()=>new TurnJournal(root),"unsafe id: "+invalid);
        }
        if (!OperatingSystem.IsWindows())
        {
            File.WriteAllText(pointer,"3");
            Directory.CreateSymbolicLink(Path.Combine(root,"3"),next);
            Reject(()=>new TurnJournal(root),"reject symlinked turn folder");
        }
        Check(!Operation.Describe(ToolFor("excel_object"),Args(new {action="get"})).Mutating,"native property read");
        Check(Operation.Describe(ToolFor("excel_object"),Args(new {action="call"})).Mutating,"native method guarded");
        Check(!Operation.Describe(ToolFor("save_workbook_copy"),Args(new {path="secret"})).Mutating,"external output only");
        var unsafeInput=Operation.Describe(read,Args(new {sheet=@"C:\secret",range="=secret()"}));
        Check(unsafeInput.Sheet==null && unsafeInput.Range==null,"invalid addresses not persisted");
        Check(Tool.All.Where(t=>t.Mutates && t.Name is not ("save_workbook_copy" or "export_sheet_pdf"))
            .All(t=>Operation.Describe(t,Args(new {})).Mutating),"all workbook mutation tools covered");
    }
}
