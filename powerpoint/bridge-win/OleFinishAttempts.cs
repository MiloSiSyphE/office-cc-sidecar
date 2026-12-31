internal sealed class OleFinishAttempts
{
    int attempts;
    long retryAt;
    public bool Stopped {get;private set;}
    public bool Ready(long now)=>!Stopped&&now>=retryAt;

    public void Reset(){attempts=0;retryAt=0;Stopped=false;}

    public void Failed(bool transient,long now)
    {
        attempts++;
        Stopped=!transient||attempts>=2;
        if(!Stopped)retryAt=now+1500;
    }
}
