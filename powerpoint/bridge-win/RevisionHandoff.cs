// Native Office can create a visible window for an already loaded hidden
// presentation. Keep all ownership decisions in the caller's COM STA.
internal static class RevisionHandoff
{
    public static T Commit<T>(Action closePrevious,Func<bool> previousExists,
        Func<T> reveal,Action closeCandidate,Action reopenPrevious)
    {
        try{
            closePrevious();
            if(previousExists())throw new IOException("上一份锚定文稿仍打开，已停止交接。");
            return reveal();
        }catch(Exception failure){
            try{
                // Candidate can already have a window, even if publishing
                // itself failed. Always retire it before reopening anything.
                closeCandidate();
                if(!previousExists())reopenPrevious();
            }catch(Exception recovery){
                throw new IOException("交接恢复未完成。请查看诊断并重新选择最后可用的工作副本。",
                    new AggregateException(failure,recovery));
            }
            throw;
        }
    }
}
