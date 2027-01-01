internal sealed record SolverOptions
{
    public int MaxIterations { get; init; } = 48;
    public int NoProgressLimit { get; init; } = 4;
    public double HardMinFontPt { get; init; } = 10;
}

internal sealed record SolveResult(
    Plan Plan, bool Solved, IReadOnlyList<Violation> Remaining, int Iterations, OverloadCard? Overload, IReadOnlyList<CriticHintIssue> DroppedHints);

/// <summary>
/// Deep Pass geometry. Hard constraints: safe margins, non-overlap, font floor, text fit. Critic hints are soft:
/// a hint that makes the hard-violation total worse is dropped. Circuit breaker (HITL exit 2): the loop stops at
/// once when the necessary area condition fails, when the violation total has not strictly dropped for
/// NoProgressLimit iterations, or when the iteration cap is reached. A breaker result writes nothing.
/// </summary>
internal static class LayoutSolver
{
    const double Eps = 0.01;

    sealed class Rect(ShapeBox b)
    {
        public int Id = b.Id; public string Kind = b.Kind; public double X = b.X, Y = b.Y, W = b.W, H = b.H, Font = b.FontPt;
        public int Chars = b.TextChars; public bool Locked = b.Locked;
        public bool MixedFonts = b.MixedFonts;
        public bool HasText => Font > 0 && Chars > 0;
        public ShapeBox ToBox() => new(Id, Kind, X, Y, W, H, Font, Chars, Locked, MixedFonts);
    }

    public static SolveResult Solve(Slide2D slide, Constraints c, SolverOptions o, IReadOnlyList<CriticHint>? hints = null) =>
        Core(slide, c, o, hints, buildCard: true);

    internal static SolveResult Core(Slide2D slide, Constraints c, SolverOptions o, IReadOnlyList<CriticHint>? hints, bool buildCard, Slide2D? alignmentBaseline = null)
    {
        double minFont = Math.Max(c.MinFontPt, o.HardMinFontPt);
        c = c with { MinFontPt = minFont };
        double l = c.MarginLeft, t = c.MarginTop, r = slide.Width - c.MarginRight, b = slide.Height - c.MarginBottom;
        double safeW = r - l, safeH = b - t;
        var boxes = slide.Boxes.Select(x => new Rect(x)).ToList();
        Slide2D View() => slide with { Boxes = boxes.Select(x => x.ToBox()).ToList() };
        bool Fixed(Rect x) => x.Locked || Verifier.IsBackdrop(x.ToBox(), slide);

        var guides = AlignmentGuides(alignmentBaseline ?? slide).ToLookup(g => g.Shape);
        var byId = boxes.ToDictionary(x => x.Id);
        double AlignmentLoss(ShapeBox candidate) => guides[candidate.Id].Sum(g =>
            Math.Max(0, Math.Abs(Edge(candidate, g.Row, g.Edge) - Edge(byId[g.Peer].ToBox(), g.Row, g.Edge)) - g.Offset - Eps));

        SolveResult Fail(IReadOnlyList<Violation> remaining, int iterations, IReadOnlyList<CriticHintIssue> dropped) =>
            new(Plan.Empty, false, remaining, iterations, buildCard ? OverloadCard.Build(slide, c, o, remaining) : null, dropped);

        // Necessary condition: text area at the font floor must fit the safe area at all.
        double required = RequiredArea(slide, c);
        if (required > safeW * safeH)
            return Fail([new Violation("overflow", slide.Boxes.Where(x => x.HasText && !x.Locked).Select(x => x.Id).ToArray(), required - safeW * safeH)], 0, []);

        var dropped = new List<CriticHintIssue>();
        var accepted = new List<int>();
        if (hints != null)
            foreach (var h in hints)
            {
                var target = boxes.FirstOrDefault(x => x.Id == h.Id);
                if (target == null) { dropped.Add(new(h.Id, "unknown_target")); continue; }
                if (Fixed(target)) { dropped.Add(new(h.Id, "immovable_target")); continue; }
                var saved = target.ToBox();
                var proposed = saved with
                {
                    X = saved.X + h.Dx, Y = saved.Y + h.Dy,
                    W = Math.Max(1, saved.W + h.Dw), H = Math.Max(1, saved.H + h.Dh),
                    FontPt = saved.HasText && !saved.MixedFonts
                        ? Math.Clamp(saved.FontPt * h.FontScale, Math.Min(minFont, saved.FontPt), saved.FontPt)
                        : saved.FontPt,
                };
                if (PlanOps.Same(saved, proposed, Eps, Eps))
                {
                    dropped.Add(new(h.Id, saved == proposed ? "no_effect" : "below_threshold"));
                    continue;
                }
                if (AlignmentLoss(proposed) > AlignmentLoss(saved) + Eps)
                {
                    dropped.Add(new(h.Id, "alignment"));
                    continue;
                }
                double before = Total(Verifier.Check(View(), c, o.HardMinFontPt));
                (target.X, target.Y, target.W, target.H, target.Font) = (proposed.X, proposed.Y, proposed.W, proposed.H, proposed.FontPt);
                if (Total(Verifier.Check(View(), c, o.HardMinFontPt)) > before + 1e-6)
                {
                    (target.X, target.Y, target.W, target.H, target.Font) = (saved.X, saved.Y, saved.W, saved.H, saved.FontPt);
                    dropped.Add(new(h.Id, "hard_constraint"));
                }
                else accepted.Add(h.Id);
            }

        double best = double.MaxValue; int stall = 0, it = 0;
        IReadOnlyList<Violation> viol = Verifier.Check(View(), c, o.HardMinFontPt);
        while (viol.Count > 0 && it < o.MaxIterations)
        {
            it++;
            foreach (var x in boxes.Where(x => !Fixed(x))) Clamp(x);
            foreach (var x in boxes.Where(x => !Fixed(x) && x.HasText)) FixOverflow(x);
            Separate();
            viol = Verifier.Check(View(), c, o.HardMinFontPt);
            double total = Total(viol);
            if (total < best - 1e-6) { best = total; stall = 0; }
            else if (++stall >= o.NoProgressLimit) break;
        }
        if (viol.Count > 0) return Fail(viol, it, dropped);
        var plan = PlanOps.Diff(slide, View());
        if (accepted.Count > 0 && it > 0)
        {
            var moved = plan.Moves.Select(m => m.Id).ToHashSet();
            dropped.AddRange(accepted.Where(id => !moved.Contains(id)).Select(id => new CriticHintIssue(id, "overridden_by_solver")));
        }
        return new SolveResult(plan, true, viol, it, null, dropped);

        void Clamp(Rect x)
        {
            x.W = Math.Min(x.W, safeW); x.H = Math.Min(x.H, safeH);
            x.X = Math.Clamp(x.X, l, r - x.W); x.Y = Math.Clamp(x.Y, t, b - x.H);
        }

        void FixOverflow(Rect x)
        {
            for (int guard = 0; guard < 64; guard++)
            {
                double need = Verifier.NeededHeight(x.Chars, x.Font, x.W, c.LineSpacing);
                if (need <= x.H + Eps) return;
                if (need <= safeH + Eps) { x.H = need; x.Y = Math.Max(t, Math.Min(x.Y, b - x.H)); return; }
                if (!x.MixedFonts && x.Font > minFont + Eps) { x.Font = Math.Max(minFont, x.Font * 0.92); continue; }
                if (x.W < safeW - Eps) { x.W = safeW; x.X = l; continue; }
                return;
            }
        }

        bool Shrink(Rect x)
        {
            if (Fixed(x) || !x.HasText || x.MixedFonts || x.Font <= minFont + Eps) return false;
            x.Font = Math.Max(minFont, x.Font * 0.92);
            x.H = Math.Min(x.H, Verifier.NeededHeight(x.Chars, x.Font, x.W, c.LineSpacing)); // free the space the smaller font no longer needs
            return true;
        }

        void Separate()
        {
            for (int i = 0; i < boxes.Count; i++)
                for (int j = i + 1; j < boxes.Count; j++)
                {
                    Rect p = boxes[i], q = boxes[j];
                    ShapeBox bp = p.ToBox(), bq = q.ToBox();
                    if (Verifier.IsBackdrop(bp, slide) || Verifier.IsBackdrop(bq, slide) || Verifier.Contains(bp, bq) || Verifier.Contains(bq, bp)) continue;
                    if (Verifier.Separation(bp, bq) >= -Eps) continue;
                    // Later in reading order moves, so titles and upper content keep their place.
                    bool qLater = (q.Y, q.X, q.Id).CompareTo((p.Y, p.X, p.Id)) > 0;
                    Rect mover = qLater ? q : p, other = qLater ? p : q;
                    if (Fixed(mover)) (mover, other) = (other, mover);
                    if (Fixed(mover)) continue;
                    var pick = Shifts(mover, other).Concat(Fixed(other) ? [] : Shifts(other, mover))
                        .OrderBy(move => move.Overlap).ThenBy(move => move.Alignment)
                        .ThenBy(move => move.Distance).FirstOrDefault();
                    if (pick.Target is { } target) { target.X = pick.X; target.Y = pick.Y; }
                    else if (!Shrink(mover)) Shrink(other);
                }
        }

        IEnumerable<(Rect Target, double X, double Y, double Overlap, double Alignment, double Distance)> Shifts(Rect mover, Rect other)
        {
            var original = mover.ToBox();
            var shifts = new (double X, double Y)[]
            {
                (other.X + other.W + c.MinGap, mover.Y), (other.X - c.MinGap - mover.W, mover.Y),
                (mover.X, other.Y + other.H + c.MinGap), (mover.X, other.Y - c.MinGap - mover.H),
            };
            double before = Overlap(original);
            foreach (var (x, y) in shifts)
            {
                if (x < l - Eps || y < t - Eps || x + mover.W > r + Eps || y + mover.H > b + Eps) continue;
                var candidate = original with { X = x, Y = y };
                double overlap = Overlap(candidate) - before;
                if (overlap >= -Eps) continue;
                yield return (mover, x, y, overlap, AlignmentLoss(candidate), Math.Abs(x - mover.X) + Math.Abs(y - mover.Y));
            }
        }

        double Overlap(ShapeBox candidate) => boxes.Select(x => x.ToBox())
            .Where(x => x.Id != candidate.Id && !Verifier.IsBackdrop(x, slide) &&
                !Verifier.Contains(x, candidate) && !Verifier.Contains(candidate, x))
            .Sum(x => Math.Max(0, -Verifier.Separation(x, candidate)));

        static double Total(IReadOnlyList<Violation> v) => v.Sum(x => x.Magnitude);
    }

    static double Edge(ShapeBox b, bool row, int edge) => row ? b.Y + b.H * edge / 2 : b.X + b.W * edge / 2;

    static IEnumerable<(int Shape, int Peer, bool Row, int Edge, double Offset)> AlignmentGuides(Slide2D slide)
    {
        var boxes = slide.Boxes.Where(x => !Verifier.IsBackdrop(x, slide)).ToArray();
        for (int i = 0; i < boxes.Length; i++)
            for (int j = i + 1; j < boxes.Length; j++)
            {
                var a = boxes[i]; var b = boxes[j];
                double dx = Math.Max(a.X - b.Right, b.X - a.Right);
                double dy = Math.Max(a.Y - b.Bottom, b.Y - a.Bottom);
                bool row = dx >= 0 && dx <= 96 && dy < 0;
                bool column = dy >= 0 && dy <= 96 && dx < 0;
                if (!row && !column) continue;
                var guide = Enumerable.Range(0, 3).Select(edge => (edge, offset: Math.Abs(Edge(a, row, edge) - Edge(b, row, edge))))
                    .MinBy(g => g.offset);
                if (guide.offset > 15) continue;
                yield return (a.Id, b.Id, row, guide.edge, guide.offset);
                yield return (b.Id, a.Id, row, guide.edge, guide.offset);
            }
    }

    /// <summary>Text area at each box's font floor (area, not height, so side-by-side layouts are not penalised).</summary>
    internal static double RequiredArea(Slide2D s, Constraints c) =>
        s.Boxes.Where(x => x.HasText && !Verifier.Immovable(x, s))
            .Sum(x => { double f = x.MixedFonts ? x.FontPt : Math.Min(x.FontPt, c.MinFontPt); return x.TextChars * 0.6 * f * f * c.LineSpacing; });
}
