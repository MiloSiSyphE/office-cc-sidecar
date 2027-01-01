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
        public bool HasText => Font > 0 && Chars > 0;
        public ShapeBox ToBox() => new(Id, Kind, X, Y, W, H, Font, Chars, Locked);
    }

    public static SolveResult Solve(Slide2D slide, Constraints c, SolverOptions o, IReadOnlyList<CriticHint>? hints = null) =>
        Core(slide, c, o, hints, buildCard: true);

    internal static SolveResult Core(Slide2D slide, Constraints c, SolverOptions o, IReadOnlyList<CriticHint>? hints, bool buildCard)
    {
        double minFont = Math.Max(c.MinFontPt, o.HardMinFontPt);
        c = c with { MinFontPt = minFont };
        double l = c.MarginLeft, t = c.MarginTop, r = slide.Width - c.MarginRight, b = slide.Height - c.MarginBottom;
        double safeW = r - l, safeH = b - t;
        var boxes = slide.Boxes.Select(x => new Rect(x)).ToList();
        Slide2D View() => slide with { Boxes = boxes.Select(x => x.ToBox()).ToList() };
        bool Fixed(Rect x) => x.Locked || Verifier.IsBackdrop(x.ToBox(), slide);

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
                    FontPt = saved.HasText ? Math.Max(Math.Min(minFont, saved.FontPt), saved.FontPt * h.FontScale) : saved.FontPt,
                };
                if (PlanOps.Same(saved, proposed, Eps, Eps))
                {
                    dropped.Add(new(h.Id, saved == proposed ? "no_effect" : "below_threshold"));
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
                if (x.Font > minFont + Eps) { x.Font = Math.Max(minFont, x.Font * 0.92); continue; }
                if (x.W < safeW - Eps) { x.W = safeW; x.X = l; continue; }
                return;
            }
        }

        bool Shrink(Rect x)
        {
            if (Fixed(x) || !x.HasText || x.Font <= minFont + Eps) return false;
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
                    var shifts = new (double dx, double dy)[]
                    {
                        (other.X + other.W + c.MinGap - mover.X, 0), (-(mover.X + mover.W - (other.X - c.MinGap)), 0),
                        (0, other.Y + other.H + c.MinGap - mover.Y), (0, -(mover.Y + mover.H - (other.Y - c.MinGap))),
                    };
                    (double dx, double dy)? pick = null; double bestShift = double.MaxValue;
                    foreach (var s in shifts)
                    {
                        double nx = mover.X + s.dx, ny = mover.Y + s.dy;
                        if (nx < l - Eps || ny < t - Eps || nx + mover.W > r + Eps || ny + mover.H > b + Eps) continue;
                        double size = Math.Abs(s.dx) + Math.Abs(s.dy);
                        if (size < bestShift) { bestShift = size; pick = s; }
                    }
                    if (pick is { } m) { mover.X += m.dx; mover.Y += m.dy; }
                    else if (!Shrink(mover) && !Shrink(other)) { /* nothing left to try: the stall counter will trip the breaker */ }
                }
        }

        static double Total(IReadOnlyList<Violation> v) => v.Sum(x => x.Magnitude);
    }

    /// <summary>Text area at each box's font floor (area, not height, so side-by-side layouts are not penalised).</summary>
    internal static double RequiredArea(Slide2D s, Constraints c) =>
        s.Boxes.Where(x => x.HasText && !Verifier.Immovable(x, s))
            .Sum(x => { double f = Math.Min(x.FontPt, c.MinFontPt); return x.TextChars * 0.6 * f * f * c.LineSpacing; });
}
