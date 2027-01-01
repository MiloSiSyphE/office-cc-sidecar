namespace ExcelLive;

internal readonly record struct ChartHit(int Series,int Point)
{
    // Excel XlChartItem.xlSeries = 3, xlDataLabel = 0, xlErrorBars = 9.
    internal static ChartHit? Decode(int element,int series,int point)
        => (element is 3 or 0 or 9 && series>0) ? new(series,element==9?0:Math.Max(0,point)) : null;
}
