using System.Text.Json.Nodes;
using J = System.Text.Json.Nodes.JsonObject;

/// <summary>Turns extracted deck features into a Style Profile (schema v1). Holds statistics only, no deck content.</summary>
internal static class StyleModeler
{
    public static readonly string[] MetricNames =
        ["marginLeft", "marginRight", "marginTop", "marginBottom", "titleFontPt", "bodyFontPt", "lineSpacing", "whitespaceRatio", "objectGap"];
    const int PaletteSize = 12, GridItems = 4;

    public static J Build(IReadOnlyList<DeckFeatures> decks, string? name = null)
    {
        var slides = decks.SelectMany(d => d.Slides).ToList();
        var metrics = new J();
        foreach (var metric in MetricNames)
            metrics[metric] = Stats.Json(Stats.Of(slides.Where(s => s.Samples.ContainsKey(metric)).Select(s => s.Samples[metric]).ToList()));

        var colors = new Dictionary<string, int>();
        foreach (var kv in slides.SelectMany(s => s.Colors)) colors[kv.Key] = colors.GetValueOrDefault(kv.Key) + kv.Value;
        double colorTotal = colors.Values.Sum();

        return new J
        {
            ["schemaVersion"] = 1,
            ["id"] = Guid.NewGuid().ToString("D"),
            ["name"] = Clean(name, 80) is { Length: > 0 } n ? n : "Style " + DateTime.UtcNow.ToString("yyyy-MM-dd"),
            ["version"] = 1,
            ["createdUtc"] = DateTime.UtcNow.ToString("yyyy-MM-ddTHH:mm:ssZ"),
            ["sources"] = new JsonArray(decks.Select(d => (JsonNode)new J { ["hash8"] = d.Hash8, ["slides"] = d.Slides.Count }).ToArray()),
            ["metrics"] = metrics,
            ["palette"] = new JsonArray(colors.OrderByDescending(kv => kv.Value).ThenBy(kv => kv.Key).Take(PaletteSize)
                .Select(kv => (JsonNode)new J { ["rgb"] = kv.Key, ["share"] = Stats.R(kv.Value / colorTotal) }).ToArray()),
            ["archetypes"] = Archetypes(slides),
            ["llmSynthesized"] = false,
            ["semanticGuide"] = null,
            ["colorSemantics"] = new JsonArray(),
            ["lowConfidence"] = LowConfidence(metrics),
            ["tweaks"] = new J { ["count"] = 0 },
        };
    }

    /// <summary>Names of metrics whose confidence is below the trust threshold.</summary>
    public static JsonArray LowConfidence(J metrics) =>
        Arr(MetricNames.Where(m => metrics[m] is J o && Stats.Read(o).Confidence < Stats.LowConfidence));

    public static JsonArray Arr(IEnumerable<string> items) => new(items.Select(i => (JsonNode)JsonValue.Create(i)!).ToArray());

    /// <summary>Removes control characters and surrounding space, then caps the length. Null stays null.</summary>
    public static string? Clean(string? text, int max)
    {
        if (text == null) return null;
        var clean = new string(text.Where(c => !char.IsControl(c)).ToArray()).Trim();
        return clean.Length > max ? clean[..max] : clean;
    }

    /// <summary>Clusters slides by shape-kind skeleton, largest first. Each cluster keeps its first slide's skeleton.</summary>
    static JsonArray Archetypes(List<SlideFeatures> slides) => new(slides.GroupBy(s => Classify(s.Skeleton))
        .OrderByDescending(g => g.Count()).ThenBy(g => g.Key)
        .Select(g => (JsonNode)new J
        {
            ["key"] = g.Key,
            ["count"] = g.Count(),
            ["skeleton"] = new JsonArray(g.First().Skeleton.Select(i => (JsonNode)new J { ["kind"] = i.Kind, ["x"] = i.X, ["y"] = i.Y, ["w"] = i.W, ["h"] = i.H }).ToArray()),
        }).ToArray());

    static string Classify(IReadOnlyList<SkelItem> shapes)
    {
        int Count(string kind) => shapes.Count(s => s.Kind == kind);
        string lead = Count("title") > 0 ? "title+" : "";
        if (shapes.Count == 0) return "blank";
        if (Count("chart") > 0) return lead + "chart";
        if (Count("table") > 0) return lead + "table";
        if (shapes.Count - Count("title") >= GridItems) return "grid";
        if (Count("picture") > 0) return lead + "picture";
        if (Count("body") + Count("text") > 0) return lead + "body";
        return shapes.Count == 1 && lead != "" ? "title-only" : "other";
    }
}
