using System.Runtime.InteropServices;

internal static class RevisionJobs
{
    static bool FileLock(Exception e)=>e is IOException or COMException &&
        (e.HResult is unchecked((int)0x80070020) or unchecked((int)0x80070021));
    static bool BusyOffice(Exception e)=>e is COMException &&
        (e.HResult is unchecked((int)0x80010001) or unchecked((int)0x8001010A) or unchecked((int)0x800AC472));
    public static T Retry<T>(Func<T> run,CancellationToken token,Action<int,int>? retry=null)
    {
        for(int attempt=0;;attempt++){
            token.ThrowIfCancellationRequested();
            try{return run();}
            catch(Exception e) when(FileLock(e)||BusyOffice(e)){
                if(attempt==2)throw new IOException(FileLock(e)
                    ?"工作副本仍被占用。退出 Excel 编辑或释放占用文件后可重试。"
                    :"Office 正在编辑或忙碌。请先退出 Excel 单元格编辑，再重试。",e);
                retry?.Invoke(attempt+1,e.HResult);
                if(token.WaitHandle.WaitOne(140*(attempt+1)))token.ThrowIfCancellationRequested();
            }
        }
    }
}
