internal sealed record Violation(string Type, int[] Ids, double Magnitude);

/// <summary>
/// Independent hard-constraint check, deliberately simple. Used to validate solver output (tests) and by
/// the solver as the single authority for "solved". Locked shapes and full-bleed backdrops are never
/// judged: they cannot be moved, and a backdrop legitimately covers everything.
/// </summary>
internal static class Verifier
{
    const double Eps = 0.01;
    public const double TextInset = 7.2;

    public static bool IsBackdrop(ShapeBox b, Slide2D s) => !b.HasText && b.W * b.H >= 0.8 * s.Width * s.Height;
    public static bool Immovable(ShapeBox b, Slide2D s) => b.Locked || IsBackdrop(b, s);

    /// <summary>
    /// Conservative text height: 0.6 em average glyph width, 7.2 pt left/right inset, 3.6 pt top/bottom inset.
    /// Real glyph metrics are not measured, so this over-estimates narrow Latin text and fits CJK roughly.
    /// </summary>
    public static double NeededHeight(int chars, double font, double width, double lineSpacing)
    {
        double usable = Math.Max(1, width - 2 * TextInset);
        int lines = Math.Max(1, (int)Math.Ceiling(chars * 0.6 * font / usable - 1e-9));
        return lines * font * lineSpacing + TextInset;
    }

    public static bool Contains(ShapeBox a, ShapeBox b) =>
        a.X <= b.X + Eps && a.Y <= b.Y + Eps && a.Right >= b.Right - Eps && a.Bottom >= b.Bottom - Eps;

    /// <summary>Negative separation means the rectangles intersect by that many points on their easiest axis.</summary>
    public static double Separation(ShapeBox a, ShapeBox b) =>
        Math.Max(Math.Max(b.X - a.Right, a.X - b.Right), Math.Max(b.Y - a.Bottom, a.Y - b.Bottom));

    public static IReadOnlyList<Violation> Check(Slide2D s, Constraints c, double hardMinFont)
    {
        var found = new List<Violation>();
        double l = c.MarginLeft, t = c.MarginTop, r = s.Width - c.MarginRight, b = s.Height - c.MarginBottom;
        foreach (var x in s.Boxes)
        {
            if (Immovable(x, s)) continue;
            double m = Math.Max(0, l - x.X) + Math.Max(0, t - x.Y) + Math.Max(0, x.Right - r) + Math.Max(0, x.Bottom - b);
            if (m > Eps) found.Add(new Violation("margin", [x.Id], m));
            if (!x.HasText) continue;
            if (x.FontPt < hardMinFont - Eps) found.Add(new Violation("font", [x.Id], hardMinFont - x.FontPt));
            double need = NeededHeight(x.TextChars, x.FontPt, x.W, c.LineSpacing);
            if (need > x.H + Eps) found.Add(new Violation("overflow", [x.Id], need - x.H));
        }
        for (int i = 0; i < s.Boxes.Count; i++)
            for (int j = i + 1; j < s.Boxes.Count; j++)
            {
                ShapeBox a = s.Boxes[i], d = s.Boxes[j];
                if (IsBackdrop(a, s) || IsBackdrop(d, s) || Contains(a, d) || Contains(d, a)) continue;
                if (a.Locked && d.Locked) continue;
                double sep = Separation(a, d);
                if (sep < -Eps) found.Add(new Violation("overlap", [a.Id, d.Id], -sep));
            }
        return found;
    }

    public static Slide2D Apply(Slide2D s, Plan p) => PlanOps.Apply(s, p);
}
