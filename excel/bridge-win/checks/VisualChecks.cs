using ExcelLive;
using System.Text.Json;

internal static class VisualChecks
{
    public static void Run()
    {
        int n = 0;
        void Require(bool pass)
        {
            if (!pass) throw new Exception($"Visual check {n + 1} failed");
            n++;
        }
        void Reject(Action action)
        {
            try { action(); }
            catch (ArgumentException) { n++; return; }
            throw new Exception($"Visual check {n + 1} expected rejection");
        }
        JsonElement Parse(string json) => JsonSerializer.Deserialize<JsonElement>(json);
        foreach (var pair in NativeRules.Types)
        {
            Require(Guid.TryParse(NativeRules.Iid(pair.Key), out _));
            foreach (var path in pair.Value.Paths)
            {
                var fields = path.Split(':');
                Require(NativeRules.Types.ContainsKey(fields.Length == 1 ? fields[0] : fields[1]));
            }
        }
        string kind = "Worksheet";
        foreach (var step in Parse("""[["ChartObjects","Chart 1"],["Chart"],["SeriesCollection",1],["Points",3],["Format"],["Fill"],["ForeColor"]]""").EnumerateArray())
            kind = NativeRules.Step(kind, step).Kind;
        Require(kind == "Color");
        Require((int)NativeRules.Arguments(kind, "set", "RGB", ["#123456"])[0] == 0x563412);
        Require(NativeRules.Step("Worksheet", Parse("""["Range","A1:J1000"]""")).Kind == "Range");
        Reject(() => NativeRules.Step("Worksheet", Parse("""["Range","A1:J1001"]""")));
        Reject(() => NativeRules.Step("Worksheet", Parse("""["Range","Sheet2!A1"]""")));
        Reject(() => NativeRules.Step("Workbook", Parse("""["Application"]""")));
        Reject(() => NativeRules.Step("Chart", Parse("""["SeriesCollection",0]""")));
        Reject(() => NativeRules.Step("Chart", Parse("""["Axes",2,3]""")));
        Reject(() => NativeRules.Step("Series", Parse("""["Points",1,2]""")));
        Reject(() => NativeRules.Arguments("Workbook", "call", "Close", []));
        Reject(() => NativeRules.Arguments("Workbook", "call", "SaveAs", ["x"]));
        Reject(() => NativeRules.Arguments("Worksheet", "call", "Evaluate", ["x"]));
        Reject(() => NativeRules.Arguments("Shape", "set", "OnAction", ["x"]));
        Reject(() => NativeRules.Arguments("Range", "set", "Formula", ["=123"]));
        Reject(() => NativeRules.Arguments("ChartTitle", "set", "Text", [" =123"]));
        Reject(() => NativeRules.Arguments("Fill", "call", "Patterned", [99.0]));
        Reject(() => VisualRules.Scale("NaN"));
        Require(VisualRules.Scale("auto") == null && VisualRules.Scale("0.125") == 0.125);
        Reject(() => VisualRules.RequireActions(Parse("""{"item":"x"}"""), ["field"]));
        Reject(() => VisualRules.RequireActions(Parse("{}"), ["field"], "field"));
        Console.WriteLine($"{n} visual and native object checks passed.");
    }
}
