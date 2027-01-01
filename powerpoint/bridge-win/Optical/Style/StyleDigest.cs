using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using J = System.Text.Json.Nodes.JsonObject;

/// <summary>
/// The only profile view that ever reaches a model. It is built from an allow-list of numbers and short fixed tokens,
/// so no name, path or deck text can flow through, whatever the profile holds.
/// </summary>
internal static class StyleDigest
{
    static readonly Regex Rgb = new("^#[0-9A-F]{6}$"), Key = new("^[a-z+-]{1,24}$");

    public static string ForLlm(J profile)
    {
        var metrics = new J();
        foreach (var metric in StyleModeler.MetricNames)
        {
            if (profile["metrics"]?[metric] is not J node) continue;
            var d = Stats.Read(node);
            metrics[metric] = new J { ["mean"] = Stats.R(d.Mean), ["std"] = Stats.R(d.Std), ["p10"] = d.P10, ["p50"] = d.P50, ["p90"] = d.P90, ["n"] = d.N, ["confidence"] = d.Confidence };
        }
        var sources = (profile["sources"] as JsonArray)?.OfType<J>().ToList() ?? [];
        var palette = (profile["palette"] as JsonArray)?.OfType<J>().Where(p => Rgb.IsMatch(p["rgb"]?.ToString() ?? ""))
            .Select(p => (JsonNode)new J { ["rgb"] = p["rgb"]!.ToString(), ["share"] = Stats.R(Stats.Num(p["share"])) }).ToArray() ?? [];
        var archetypes = (profile["archetypes"] as JsonArray)?.OfType<J>().Where(a => Key.IsMatch(a["key"]?.ToString() ?? ""))
            .Select(a => (JsonNode)new J { ["key"] = a["key"]!.ToString(), ["count"] = (int)Stats.Num(a["count"]) }).ToArray() ?? [];
        var known = StyleModeler.MetricNames.Append("singleDeck").ToHashSet();
        var lowConfidence = (profile["lowConfidence"] as JsonArray)?.Select(x => x?.ToString() ?? "").Where(known.Contains) ?? [];

        return new J
        {
            ["decks"] = sources.Count,
            ["slides"] = sources.Sum(s => (int)Stats.Num(s["slides"])),
            ["metrics"] = metrics,
            ["palette"] = new JsonArray(palette),
            ["archetypes"] = new JsonArray(archetypes),
            ["lowConfidence"] = StyleModeler.Arr(lowConfidence),
        }.ToJsonString(Wire.Json);
    }
}
