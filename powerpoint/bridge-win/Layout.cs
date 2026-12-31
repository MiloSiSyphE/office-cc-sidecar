using System.Globalization;
using System.Runtime.InteropServices;
using System.Text.Json.Nodes;
using static Optics;

internal static class Layout
{
    // Shapes passed by the dispatcher are borrowed on its STA. Release only
    // child objects acquired here, in the reverse order of acquisition.
    private sealed class Scope : IDisposable
    {
        private readonly List<object> refs = new();
        public dynamic Take(object value)
        {
            if (value != null && Marshal.IsComObject(value)) refs.Add(value);
            return value!;
        }
        public void Dispose()
        {
            if (OperatingSystem.IsWindows())
                for (int i = refs.Count - 1; i >= 0; i--)
                    try { Marshal.ReleaseComObject(refs[i]); } catch (InvalidComObjectException) { }
        }
    }
    private static string S(JsonObject a, string k, string fallback = "") => a[k]?.GetValue<string>() ?? fallback;
    private static bool B(JsonObject a, string k, bool fallback = false) => a[k]?.GetValue<bool>() ?? fallback;
    private static double N(JsonObject a, string k, double fallback = 0, double lo = -100000, double hi = 100000)
    {
        if (a[k] is null) return fallback;
        if (!double.TryParse(a[k]!.ToString(), NumberStyles.Float, CultureInfo.InvariantCulture, out var value)
            || !double.IsFinite(value) || value < lo || value > hi)
            throw new ArgumentException($"{k} 须在 {lo} 到 {hi} 之间。");
        return value;
    }
    static double R(double n) => Math.Round(n, 3);
    static double D(object value) => Convert.ToDouble(value, CultureInfo.InvariantCulture);
    static int I(object value) => Convert.ToInt32(value, CultureInfo.InvariantCulture);
    static T Probe<T>(Func<T> read, T otherwise = default!)
    {
        try { return read(); } catch (Exception ex) when (ex is COMException or
            Microsoft.CSharp.RuntimeBinder.RuntimeBinderException or InvalidCastException or NullReferenceException or
            IOException or UnauthorizedAccessException or ExternalException or InvalidComObjectException or
            DllNotFoundException or EntryPointNotFoundException) { return otherwise; }
    }

    public static object Run(string op, dynamic slide, List<object> shapes, JsonObject a)
    {
        if (op == "layout_audit") return Audit((object)slide, a);
        if (shapes.Count == 0) throw new ArgumentException("请先在 PowerPoint 选中对象。");
        return op switch
        {
            "layout_preview" or "layout_align" => Align(Page((object)slide), shapes, a, op == "layout_align"),
            "layout_transform" => Transform(shapes, a),
            "style_extract" => Extract(shapes[0], true),
            "style_apply" => Apply(shapes, a),
            _ => throw new ArgumentException("未知的版式操作。")
        };
    }

    private static Box Page(dynamic slide)
    {
        using var c = new Scope();
        dynamic pres = c.Take(slide.Parent);
        dynamic page = c.Take(pres.PageSetup);
        return new(0, 0, D(page.SlideWidth), D(page.SlideHeight));
    }

    private static Box Frame(dynamic s) => new(D(s.Left), D(s.Top), D(s.Width), D(s.Height));
    private static Mark Visible(dynamic s, Box raw, double threshold)
    {
        double angle = Probe<double>(() => D(s.Rotation));
        var extents = raw.Rotated(angle);
        using var c = new Scope();
        // Two charts with different tick labels should align on the plot, not on the legend.
        if (Math.Abs(angle) < .01 && Probe<bool>(() => I(s.HasChart) == -1))
        {
            var plot = Probe<Box?>(() =>
            {
                dynamic chart = c.Take(s.Chart);
                dynamic p = c.Take(chart.PlotArea);
                return new Box(raw.X + D(p.InsideLeft), raw.Y + D(p.InsideTop), D(p.InsideWidth), D(p.InsideHeight));
            });
            if (plot is { W: > 0, H: > 0 } area) return Mark.Rect(area, "图表绘图区");
        }
        int type = Probe<int>(() => I(s.Type));
        bool bareText = Probe<bool>(() => I(s.HasTextFrame) == -1 && I(c.Take(s.TextFrame2).HasText) == -1
            && I(c.Take(s.Fill).Visible) == 0 && I(c.Take(s.Line).Visible) == 0);
        Box? textBounds = bareText ? Probe<Box?>(() =>
        {
            dynamic tr = c.Take(c.Take(s.TextFrame2).TextRange);
            return new Box(D(tr.BoundLeft), D(tr.BoundTop), D(tr.BoundWidth), D(tr.BoundHeight));
        }) : null;
        // Discard the shape's temporary PNG immediately after reading it.
        if (OperatingSystem.IsWindows() && extents.W * extents.H < 6_000_000)
        {
            string path = Path.Combine(Path.GetTempPath(), $"ppl-{Guid.NewGuid():N}.png");
            try
            {
                Mark? raster = Probe<Mark?>(() =>
                {
                    s.Export(path, 2); // ppShapeFormatPNG
                    return Optics.Read(path, extents, threshold, bareText || type is 11 or 13 or 28 or 29);
                });
                if (raster is Mark m)
                {
                    // A tightly cropped text export can omit the textbox's margins.
                    // In that case keep its relative mass, mapped onto actual glyph bounds.
                    if (textBounds is { W: > 0, H: > 0 } b && m.Bounds.W > 0 && m.Bounds.H > 0 &&
                        (m.Bounds.W > b.W * 1.25 + 2 || m.Bounds.H > b.H * 1.25 + 2))
                        return new(b, b.X + b.W * (m.Cx - m.Bounds.X) / m.Bounds.W,
                            b.Y + b.H * (m.Cy - m.Bounds.Y) / m.Bounds.H, "文字边界与 PNG 重心");
                    return m;
                }
            }
            finally { try { File.Delete(path); } catch (IOException) { } catch (UnauthorizedAccessException) { } }
        }
        if (textBounds is { W: > 0, H: > 0 } text) return Mark.Rect(text, "文字边界");
        return Mark.Rect(extents, "几何回退");
    }

    private readonly record struct Shift(double X, double Y);
    private static Shift[] Plan(Mark[] marks, Box page, JsonObject a)
    {
        string mode = S(a, "mode", "left"), reference = S(a, "reference", "selection");
        if (reference is not ("selection" or "slide" or "first")) throw new ArgumentException("参考对象应为 selection、slide 或 first。");
        if (marks.Length < (reference == "slide" ? 1 : 2))
            throw new ArgumentException("请至少选择两个对象，或将参考范围设为幻灯片。");
        double dx = N(a, "dx"), dy = N(a, "dy");
        var shifts = new Shift[marks.Length];
        if (mode is "horizontal" or "vertical")
        {
            bool horizontal = mode == "horizontal";
            double Start(Mark m) => horizontal ? m.Bounds.X : m.Bounds.Y;
            double Length(Mark m) => horizontal ? m.Bounds.W : m.Bounds.H;
            int[] order = Enumerable.Range(0, marks.Length).OrderBy(i => Start(marks[i])).ToArray();
            double total = marks.Sum(Length), space = Length(Mark.Rect(page, ""));
            bool fixedGap = a["gap"] != null;
            if (marks.Length < 3 && reference != "slide" && !fixedGap)
                throw new ArgumentException("自动等距至少需要三个对象。两个对象请指定间距，或改为相对幻灯片分布。");
            double start = Start(marks[order[0]]);
            double span = marks.Max(m => Start(m) + Length(m)) - start;
            double gap = fixedGap ? N(a, "gap") : reference == "slide" ? (space - total) / (marks.Length + 1) : (span - total) / (marks.Length - 1);
            if (!fixedGap && gap < -.001)
                throw new ArgumentException("可用空间不足。请拉开两端或明确指定固定间距。");
            if (reference == "slide") start = (space - total - gap * (marks.Length - 1)) / 2;
            if (reference == "first")
            {
                start = Start(marks[0]);
                foreach (int i in order) { if (i == 0) break; start -= Length(marks[i]) + gap; }
            }
            foreach (int i in order)
            {
                double distance = start - Start(marks[i]);
                shifts[i] = horizontal ? new(distance + dx, dy) : new(dx, distance + dy);
                start += Length(marks[i]) + gap;
            }
        }
        else
        {
            double Edge(Mark m) => mode switch
            {
                "left" => m.Bounds.X, "center" => m.Cx, "right" => m.Bounds.Right,
                "top" => m.Bounds.Y, "middle" => m.Cy, "bottom" => m.Bounds.Bottom,
                _ => throw new ArgumentException("不支持该对齐方式。")
            };
            double x = marks.Min(m => m.Bounds.X), y = marks.Min(m => m.Bounds.Y);
            var union = new Box(x, y, marks.Max(m => m.Bounds.Right) - x, marks.Max(m => m.Bounds.Bottom) - y);
            double anchor = Edge(reference == "first" ? marks[0] : Mark.Rect(reference == "slide" ? page : union, ""));
            for (int i = 0; i < marks.Length; i++)
            {
                double delta = anchor - Edge(marks[i]);
                shifts[i] = mode is "left" or "center" or "right" ? new(delta + dx, dy) : new(dx, delta + dy);
            }
        }
        if (reference == "first") shifts[0] = new(0, 0);
        return shifts;
    }

    private static object Align(Box page, List<object> shapes, JsonObject a, bool apply)
    {
        bool optical = B(a, "optical", true);
        double threshold = N(a, "threshold", .08, 0, 1);
        var boxes = shapes.Select(s => Frame(s)).ToArray();
        var marks = shapes.Select((s, i) => optical ? Visible(s, boxes[i], threshold) : Mark.Rect(boxes[i], "几何外框")).ToArray();
        var shifts = Plan(marks, page, a);
        var moves = new List<object>();
        for (int i = 0; i < boxes.Length; i++)
        {
            dynamic s = shapes[i];
            var d = shifts[i]; var box = boxes[i]; var m = marks[i]; var ink = m.Bounds;
            double x = box.X + d.X, y = box.Y + d.Y;
            if (apply)
            {
                if (Math.Abs(d.X) > .0005) s.Left = (float)x;
                if (Math.Abs(d.Y) > .0005) s.Top = (float)y;
                x = D(s.Left); y = D(s.Top);
            }
            moves.Add(new
            {
                id = I(s.Id), name = (string)s.Name, dx = R(x - box.X), dy = R(y - box.Y), x = R(x), y = R(y), source = m.Source,
                before = new { x = R(box.X), y = R(box.Y), w = R(box.W), h = R(box.H) },
                visibleBefore = new { x = R(ink.X), y = R(ink.Y), w = R(ink.W), h = R(ink.H), cx = R(m.Cx), cy = R(m.Cy) },
                outside = x < -.01 || y < -.01 || x + box.W > page.W + .01 || y + box.H > page.H + .01
            });
        }
        return new { moves, applied = apply, optical, mode = S(a, "mode", "left"), reference = S(a, "reference", "selection") };
    }

    private static object Transform(List<object> shapes, JsonObject a)
    {
        bool apply = !B(a, "preview");
        string match = S(a, "match");
        if (match is not ("" or "width" or "height" or "both")) throw new ArgumentException("match 应为 width、height 或 both。");
        var boxes = shapes.Select(s => Frame(s)).ToArray();
        double minX = boxes.Min(b => b.X), minY = boxes.Min(b => b.Y);
        double dx = N(a, "x", minX) - minX + N(a, "dx"), dy = N(a, "y", minY) - minY + N(a, "dy");
        bool setW = a["w"] != null || match is "width" or "both";
        bool setH = a["h"] != null || match is "height" or "both";
        bool preserve = B(a, "lockAspect", match == "" && setW != setH);
        double w = N(a, "w", boxes[0].W, .01, 100000), h = N(a, "h", boxes[0].H, .01, 100000);
        double angle = N(a, "rotation");
        var moves = new List<object>();
        for (int i = 0; i < shapes.Count; i++)
        {
            dynamic s = shapes[i];
            var box = boxes[i];
            double width = setW ? w : box.W, height = setH ? h : box.H;
            double x = box.X + dx, y = box.Y + dy;
            if (preserve && (setW || setH) && box.W > 0 && box.H > 0)
            {
                double scale = setW && setH ? Math.Min(w / box.W, h / box.H) : setW ? w / box.W : h / box.H;
                width = box.W * scale; height = box.H * scale;
            }
            if (apply)
            {
                if (setW || setH)
                {
                    int old = I(s.LockAspectRatio);
                    try
                    {
                        if (old == -1) s.LockAspectRatio = 0;
                        if (Math.Abs(width - box.W) > .0005) s.Width = (float)width;
                        if (Math.Abs(height - box.H) > .0005) s.Height = (float)height;
                    }
                    finally { if (old == -1) s.LockAspectRatio = -1; }
                }
                if (a["rotation"] != null) s.Rotation = (float)angle;
                if (setW || setH || dx != 0) s.Left = (float)x;
                if (setW || setH || dy != 0) s.Top = (float)y;
                x = D(s.Left); y = D(s.Top); width = D(s.Width); height = D(s.Height);
            }
            moves.Add(new { id = I(s.Id), name = (string)s.Name, x = R(x), y = R(y), w = R(width), h = R(height),
                dx = R(x - box.X), dy = R(y - box.Y), rotation = R(apply || a["rotation"] == null ? Probe<double>(() => D(s.Rotation)) : angle) });
        }
        return new { moves, applied = apply };
    }

    private readonly record struct Inspected(int Id, string Name, Box Bounds);
    private static object Audit(dynamic slide, JsonObject a)
    {
        double tolerance = N(a, "tolerance", 3, 0, 72);
        Box page = Page((object)slide);
        using var c = new Scope();
        dynamic all = c.Take(slide.Shapes);
        int count = I(all.Count);
        var issues = new List<object>();
        int issueCount = 0;
        void Issue(string type, int[] ids, string message)
        {
            issueCount++;
            if (issues.Count < 150) issues.Add(new { type, ids, message });
        }
        var entries = new List<Inspected>();
        for (int i = 1; i <= count; i++)
        {
            using var child = new Scope();
            dynamic s = child.Take(all.Item(i));
            if (Probe<int>(() => I(s.Visible), -1) == 0) continue;
            int id = I(s.Id);
            string name = (string)s.Name;
            Box box = Frame((object)s);
            double angle = Probe<double>(() => D(s.Rotation));
            Box extent = box.Rotated(angle);
            if (extent.X < -.1 || extent.Y < -.1 || extent.Right > page.W + .1 || extent.Bottom > page.H + .1)
                Issue("outside", new[] { id }, $"“{name}” 的外框超出幻灯片。");
            bool overflow = Probe<bool>(() =>
            {
                if (I(s.HasTextFrame) != -1 || Math.Abs(angle) > .01) return false;
                dynamic text = child.Take(s.TextFrame2);
                if (I(text.HasText) != -1) return false;
                dynamic range = child.Take(text.TextRange);
                return D(range.BoundHeight) > box.H - D(text.MarginTop) - D(text.MarginBottom) + 1.5 ||
                       D(range.BoundWidth) > box.W - D(text.MarginLeft) - D(text.MarginRight) + 1.5;
            });
            if (overflow) Issue("overflow", new[] { id }, $"“{name}” 文字可能超出内容区，请检查换行和内边距。");
            // Lines and full-page backgrounds are not competing content areas.
            if (extent.W > 1 && extent.H > 1 && I(s.Type) != 9 && extent.W * extent.H < page.W * page.H * .95)
                entries.Add(new(id, name, extent));
        }
        for (int i = 0; i < entries.Count; i++)
        for (int j = 0; j < i; j++)
        {
            var u = entries[j]; var v = entries[i];
            var b = u.Bounds; var d = v.Bounds;
            double ox = Math.Min(b.Right, d.Right) - Math.Max(b.X, d.X);
            double oy = Math.Min(b.Bottom, d.Bottom) - Math.Max(b.Y, d.Y);
            double share = (ox > 1 && oy > 1) ? ox * oy / Math.Min(b.W * b.H, d.W * d.H) : 0;
            // Fully nested labels inside a large panel are often deliberate.
            if (share > .015 && (share < .99 || Math.Min(b.W * b.H, d.W * d.H) > .85 * Math.Max(b.W * b.H, d.W * d.H)))
                Issue("overlap", new[] { u.Id, v.Id }, $"“{u.Name}” 和“{v.Name}” 外框重叠 {R(ox)} × {R(oy)} pt，请核对图层。");
            if (share > 0) continue;
            bool row = ox <= 0 && oy > Math.Min(b.H, d.H) * .5;
            bool column = oy <= 0 && ox > Math.Min(b.W, d.W) * .5;
            if (!row && !column) continue;
            double delta = row ? d.Y - b.Y : d.X - b.X;
            if (Math.Abs(delta) > .05 && Math.Abs(delta) <= tolerance)
                Issue("alignment", new[] { u.Id, v.Id }, $"“{u.Name}” 与“{v.Name}” 的{(row ? "顶边" : "左边")}相差 {R(Math.Abs(delta))} pt。");
        }
        return new { count, issueCount, issues, truncated = issueCount > issues.Count, tolerance, width = page.W, height = page.H };
    }

    // Office RGB stores red in the low byte (Windows COLORREF).
    private static int Rgb(string value)
    {
        if (value.Length != 7 || value[0] != '#' ||
            !int.TryParse(value[1..], NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out int n))
            throw new ArgumentException("颜色须使用 #RRGGBB。填充、描边另支持 none。");
        return ((n >> 16) & 255) | (n & 0xff00) | ((n & 255) << 16);
    }
    private static string? Css(int n) => n < 0 ? null : $"#{n & 255:X2}{(n >> 8) & 255:X2}{(n >> 16) & 255:X2}";
    private static readonly string[] TextKeys = { "font", "fontCn", "color", "size", "bold", "italic", "align" };
    private static readonly string[] Alignments = { "", "left", "center", "right", "justify" };
    private static readonly string[] BasicKeys = TextKeys.Concat(new[] { "fill", "fillOpacity", "stroke", "strokeWidth" }).ToArray();

    private static JsonObject Extract(dynamic s, bool rich)
    {
        using var c = new Scope();
        var result = new JsonObject();
        void Add(string key, Func<JsonNode?> get)
        {
            if (Probe(get) is JsonNode value) result[key] = value;
        }
        bool table = rich && Probe<bool>(() => I(s.HasTable) == -1);
        bool chart = rich && Probe<bool>(() => I(s.HasChart) == -1);
        if (table)
        {
            dynamic t = c.Take(s.Table);
            Add("tableHeader", () => Extract((object)c.Take(c.Take(t.Cell(1, 1)).Shape), false));
            if (I(c.Take(t.Rows).Count) > 1)
                Add("tableBody", () => Extract((object)c.Take(c.Take(t.Cell(2, 1)).Shape), false));
            return result;
        }
        if (chart)
        {
            Add("seriesColors", () =>
            {
                var colors = new JsonArray();
                dynamic series = c.Take(c.Take(s.Chart).SeriesCollection());
                int count = I(series.Count);
                for (int i = 1; i <= count; i++)
                {
                    dynamic item = c.Take(series.Item(i));
                    dynamic format = c.Take(item.Format);
                    dynamic ink = IsLine(I(item.ChartType)) ? c.Take(format.Line) : c.Take(format.Fill);
                    string? color = Css(I(c.Take(ink.ForeColor).RGB));
                    if (color is null) return null;
                    colors.Add(color);
                }
                return count > 0 ? colors : null;
            });
        }
        if (Probe<bool>(() => I(s.HasTextFrame) == -1))
        {
            dynamic tr = c.Take(c.Take(s.TextFrame2).TextRange);
            dynamic f = c.Take(tr.Font);
            Add("font", () => NonEmpty((string?)f.Name));
            Add("fontCn", () => NonEmpty((string?)f.NameFarEast));
            Add("size", () => Positive(D(f.Size)));
            Add("bold", () => Tri(I(f.Bold)));
            Add("italic", () => Tri(I(f.Italic)));
            Add("color", () => Css(I(c.Take(c.Take(f.Fill).ForeColor).RGB)));
            Add("align", () => { int i = I(c.Take(tr.ParagraphFormat).Alignment); return i > 0 && i < Alignments.Length ? Alignments[i] : null; });
        }
        Add("fill", () =>
        {
            dynamic fill = c.Take(s.Fill);
            return I(fill.Visible) == 0 ? "none" : I(fill.Type) == 1 ? Css(I(c.Take(fill.ForeColor).RGB)) : null;
        });
        if (result["fill"] is not null && S(result, "fill") != "none")
            Add("fillOpacity", () => R(1 - D(c.Take(s.Fill).Transparency)));
        Add("stroke", () =>
        {
            dynamic line = c.Take(s.Line);
            return I(line.Visible) == 0 ? "none" : Css(I(c.Take(line.ForeColor).RGB));
        });
        if (result["stroke"] is not null && S(result, "stroke") != "none")
            Add("strokeWidth", () => Positive(D(c.Take(s.Line).Weight)));
        return result;

        static string? NonEmpty(string? s) => string.IsNullOrWhiteSpace(s) ? null : s;
        static JsonNode? Positive(double n) => n > 0 ? JsonValue.Create(R(n)) : null;
        static JsonNode? Tri(int n) => n is 0 or -1 ? JsonValue.Create(n == -1) : null;
    }
    private static bool IsLine(int kind) => kind is 4 or 63 or 64 or 65 or 66 or 67 or -4169 or 72 or 73 or 74 or 75;

    private static void ValidateStyle(JsonObject a, bool rich)
    {
        foreach (string k in new[] { "color", "fill", "stroke" })
            if (a[k] != null && (k == "color" || S(a, k) != "none")) Rgb(S(a, k));
        if (a["size"] != null) N(a, "size", 0, .1, 4000);
        if (a["strokeWidth"] != null) N(a, "strokeWidth", 0, 0, 1584);
        if (a["fillOpacity"] != null) N(a, "fillOpacity", 1, 0, 1);
        if (a["align"] != null && Array.IndexOf(Alignments, S(a, "align")) < 1)
            throw new ArgumentException("文字对齐可选 left、center、right 或 justify。");
        foreach (string k in new[] { "font", "fontCn" })
            if (a[k] != null && string.IsNullOrWhiteSpace(S(a, k))) throw new ArgumentException("字体名称不能为空。");
        _ = B(a, "bold"); _ = B(a, "italic");
        if (!rich) return;
        if (a["seriesColors"] != null)
        {
            if (a["seriesColors"] is not JsonArray { Count: > 0 } colors) throw new ArgumentException("图表配色须包含至少一种颜色。");
            foreach (var color in colors) Rgb(color?.GetValue<string>() ?? "");
        }
        foreach (string k in new[] { "tableHeader", "tableBody" })
            if (a[k] != null) ValidateStyle(a[k]!.AsObject(), false);
    }
    private static object Apply(List<object> shapes, JsonObject a)
    {
        ValidateStyle(a, true);
        var changed = new List<int>();
        var skipped = new List<int>();
        var warnings = new HashSet<string>();
        foreach (dynamic s in shapes)
        {
            using var c = new Scope();
            int id = I(s.Id);
            bool updated = false;
            if (Probe<bool>(() => I(s.HasTable) == -1))
            {
                dynamic table = c.Take(s.Table);
                int n = I(c.Take(table.Rows).Count), m = I(c.Take(table.Columns).Count);
                for (int row = 1; row <= n; row++)
                {
                    var nested = a[row == 1 ? "tableHeader" : "tableBody"] as JsonObject;
                    JsonObject style = new();
                    foreach (var k in BasicKeys)
                        if ((nested?[k] ?? a[k]) is JsonNode v) style[k] = v.DeepClone();
                    if (style.Count == 0) continue;
                    for (int col = 1; col <= m; col++)
                    {
                        using var cell = new Scope();
                        dynamic item = cell.Take(table.Cell(row, col));
                        updated |= Basic((object)cell.Take(item.Shape), style, warnings, true);
                    }
                }
            }
            else
            {
                updated = Basic((object)s, a, warnings, false);
                if (a["seriesColors"] is JsonArray palette && Probe<bool>(() => I(s.HasChart) == -1))
                {
                    dynamic series = c.Take(c.Take(s.Chart).SeriesCollection());
                    int count = I(series.Count);
                    for (int i = 1; i <= count; i++)
                    {
                        dynamic item = c.Take(series.Item(i));
                        dynamic format = c.Take(item.Format);
                        bool line = IsLine(I(item.ChartType));
                        dynamic ink = line ? c.Take(format.Line) : c.Take(format.Fill);
                        if (!line) ink.Solid();
                        dynamic color = c.Take(ink.ForeColor);
                        color.RGB = Rgb(palette[(i - 1) % palette.Count]!.GetValue<string>());
                        updated = true;
                    }
                }
            }
            (updated ? changed : skipped).Add(id);
        }
        if (changed.Count == 0) throw new ArgumentException("当前选择不支持所选样式。请检查对象类型和勾选的属性。");
        return new { changed, skipped, warnings };
    }
    private static bool Basic(dynamic s, JsonObject a, HashSet<string> warnings, bool cell)
    {
        using var c = new Scope();
        bool changed = false;
        if (TextKeys.Any(k => a[k] != null) && Probe<bool>(() => I(s.HasTextFrame) == -1))
        {
            dynamic tr = c.Take(c.Take(s.TextFrame2).TextRange);
            dynamic f = c.Take(tr.Font);
            if (a["font"] != null) f.Name = S(a, "font");
            if (a["fontCn"] != null) f.NameFarEast = S(a, "fontCn");
            if (a["size"] != null) f.Size = (float)N(a, "size");
            if (a["bold"] != null) f.Bold = B(a, "bold") ? -1 : 0;
            if (a["italic"] != null) f.Italic = B(a, "italic") ? -1 : 0;
            if (a["color"] != null)
            {
                dynamic fill = c.Take(f.Fill); fill.Solid(); fill.Visible = -1;
                dynamic color = c.Take(fill.ForeColor);
                color.RGB = Rgb(S(a, "color"));
            }
            if (a["align"] != null)
            {
                dynamic para = c.Take(tr.ParagraphFormat);
                para.Alignment = Array.IndexOf(Alignments, S(a, "align"));
            }
            changed = true;
        }
        if (a["fill"] != null || a["fillOpacity"] != null)
        {
            dynamic fill = c.Take(s.Fill);
            if (a["fill"] != null)
            {
                if (S(a, "fill") == "none") fill.Visible = 0;
                else
                {
                    fill.Solid(); fill.Visible = -1;
                    dynamic color = c.Take(fill.ForeColor); color.RGB = Rgb(S(a, "fill"));
                }
            }
            if (a["fillOpacity"] != null) fill.Transparency = (float)(1 - N(a, "fillOpacity"));
            changed = true;
        }
        if (a["stroke"] != null || a["strokeWidth"] != null)
        {
            if (cell) { warnings.Add("表格保留原单元格边框。"); return changed; }
            dynamic line = c.Take(s.Line);
            if (a["stroke"] != null)
            {
                if (S(a, "stroke") == "none") line.Visible = 0;
                else
                {
                    line.Visible = -1;
                    dynamic color = c.Take(line.ForeColor); color.RGB = Rgb(S(a, "stroke"));
                }
            }
            if (a["strokeWidth"] != null) line.Weight = (float)N(a, "strokeWidth");
            changed = true;
        }
        return changed;
    }
    // Platform-neutral regression checks. No live Office state is touched.
    public static int SelfTest()
    {
        int count=0;
        void Check(bool ok, string label)
        {
            if (!ok) throw new InvalidOperationException($"Layout self-test failed: {label}");
            count++;
        }
        static bool Near(double actual, double wanted) => Math.Abs(actual - wanted) < .001;
        static JsonObject Args(string raw) => JsonNode.Parse(raw)!.AsObject();
        var pixels = new byte[5 * 5 * 4];
        void Pixel(int x, int y, byte alpha)
        {
            int p = (x + y * 5) * 4;
            pixels[p] = pixels[p + 1] = pixels[p + 2] = 0;
            pixels[p + 3] = alpha;
        }
        var frame = new Box(12, 20, 50, 100);
        Pixel(1, 1, 255); Pixel(1, 2, 255); Pixel(3, 2, 255); Pixel(4, 4, 10);
        var ink = Measure(pixels, 5, 5, frame, .08, true)!.Value;
        Check(ink.Bounds == new Box(22, 40, 30, 40), "transparent padding and shadow rejection");
        Check(Near(ink.Cx, 12 + 65d / 3) && Near(ink.Cy, 20 + 130d / 3), "asymmetric centroid");
        Check(Measure(pixels, 5, 5, frame, .01, true)!.Value.Bounds.Right == frame.Right, "cutoff adjustable");
        Array.Fill<byte>(pixels, 255);
        Check(Measure(pixels, 5, 5, frame, .08, true) == null, "no ink on background");
        Pixel(2, 3, 255);
        Check(Measure(pixels, 5, 5, frame, .08, true)!.Value.Bounds == new Box(32, 80, 10, 20), "flat matte removal");
        Check(Measure(pixels, 5, 5, frame, .08, false)!.Value.Bounds == frame, "filled shape");
        var rotated = frame.Rotated(90);
        Check(Near(rotated.W, frame.H) && Near(rotated.H, frame.W) && Near(rotated.Cx, frame.Cx), "rotation");
        var page = new Box(0, 0, 960, 540);
        var a = Mark.Rect(new Box(50, 60, 100, 100), "");
        var b = Mark.Rect(new Box(190, 90, 60, 80), "");
        var d = Mark.Rect(new Box(410, 150, 80, 100), "");
        var m = new[] { a, b, d };
        var expectations = new Dictionary<string, Shift>
        {
            ["left"] = new(-140,0), ["center"] = new(-120,0), ["right"] = new(-100,0),
            ["top"] = new(0,-30), ["middle"] = new(0,-20), ["bottom"] = new(0,-10)
        };
        foreach (var pair in expectations)
        {
            Shift[] plan = Plan(m, page, new JsonObject { ["mode"] = pair.Key, ["reference"] = "first" });
            Check(plan[1] == pair.Value && plan[0] == default, pair.Key);
        }
        var p = Plan(new[] { ink }, page, Args("""{"mode":"center","reference":"slide","dx":0.25}"""));
        Check(Near(p[0].X, 480.25 - ink.Cx), "optical page center");
        Check(Plan(m, page, Args("""{"mode":"horizontal"}"""))[1].X == 60, "unequal widths");
        Check(Plan(new[] { b, d, a }, page, Args("""{"mode":"horizontal","gap":12,"reference":"first"}"""))[2].X == 28, "pin unsorted first");
        Check(Plan(m, page, Args("""{"mode":"vertical","gap":4}"""))[2].Y == 98, "vertical gap");
        Check(Plan(m, page, Args("""{"mode":"horizontal","reference":"slide"}"""))[0].X == 130, "slide margins");
        Check(Css(Rgb("#FA014B")) == "#FA014B", "COLORREF");
        bool bad = false;
        try { ValidateStyle(Args("""{"tableHeader":{"fill":"#xx"}}"""), true); } catch (ArgumentException) { bad = true; }
        Check(bad, "validate nested style before mutation");

        // Exercise the same late-bound dispatch as Office without activating Office.
        var slide = new { Parent = new { PageSetup = new { SlideWidth = 960f, SlideHeight = 540f } } };
        dynamic sample = new System.Dynamic.ExpandoObject();
        sample.Id = 1; sample.Name = "A"; sample.Left = 12f; sample.Top = 24f;
        sample.Width = 100f; sample.Height = 80f; sample.Rotation = 0f; sample.LockAspectRatio = -1;
        sample.HasChart = -1; sample.HasTable = 0; sample.HasTextFrame = 0;
        sample.Chart = new { PlotArea = new { InsideLeft = 15f, InsideTop = 10f, InsideWidth = 80f, InsideHeight = 50f } };
        var targets = new List<object> { sample };
        var options = Args("""{"mode":"left","reference":"slide","dx":40}""");
        Run("layout_preview", slide, targets, options);
        Check(sample.Left == 12f, "preview is read-only");
        Run("layout_align", slide, targets, options);
        Check(sample.Left == 25f, "plot area anchor");
        options["optical"] = false;
        Run("layout_align", slide, targets, options);
        Check(sample.Left == 40f, "geometric anchor");
        Run("layout_transform", slide, targets, Args("""{"w":150,"dy":0.125}"""));
        Check(sample.Width == 150f && sample.Height == 120f && sample.LockAspectRatio == -1 &&
            sample.Top == 24.125f, "resize, nudge and restore lock");
        dynamic font = new System.Dynamic.ExpandoObject();
        font.Name = "Aptos"; font.Bold = 0; font.Italic = -1; font.Size = 20f;
        sample.HasTextFrame = -1; sample.HasChart = 0;
        sample.TextFrame2 = new { TextRange = new { Font = font, ParagraphFormat = new { Alignment = 2 } } };
        Run("style_apply", slide, targets, Args("""{"size":22,"bold":true}"""));
        var sampled = (JsonObject)Run("style_extract", slide, targets, new JsonObject());
        Check(B(sampled, "bold") && B(sampled, "italic") && S(sampled, "font") == "Aptos" &&
            S(sampled, "align") == "center" && N(sampled, "size") == 22, "field-level style round trip");
        return count;
    }
}
