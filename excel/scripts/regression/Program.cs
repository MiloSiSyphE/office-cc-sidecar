using ExcelLive;
using System.Text.Json;
var matrix = new DashboardPlan("Raw","直播看板","联动计算",145);
Console.WriteLine(JsonSerializer.Serialize(matrix));
