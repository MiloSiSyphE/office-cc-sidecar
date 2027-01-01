namespace ExcelLive;

internal sealed class SelectionWatchTiming(long now)
{
    const int SettleMs = 160;
    long quietUntil = now + SettleMs;
    long nextProbe, nextRefresh;
    bool pending = true;

    internal long Revision { get; private set; }

    internal void Changed(long now)
    {
        Revision++;
        pending = true;
        quietUntil = now + SettleMs;
    }

    internal bool CanProbe(long now) => now >= quietUntil && (pending || now >= nextProbe);
    internal void Probed(long now) => nextProbe = now + 320;
    internal bool CanSample(long now) => now >= quietUntil && (pending || now >= nextRefresh);

    internal bool Sampled(long revision, long now)
    {
        if (revision != Revision) return false;
        pending = false;
        nextRefresh = now + 2500;
        return true;
    }
}
