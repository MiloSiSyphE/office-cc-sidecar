/// <summary>Aligns positions to nearby shape guides or a fine baseline, preserving size and type.</summary>
internal static class GridSnap
{
    const double Magnet = 12;
    const double NeighborGap = 72;
    const double Eps = 0.01;

    public static Plan Snap(Slide2D slide, Constraints c, IReadOnlySet<int>? selectedIds = null)
    {
        var s = PlanOps.LockOutside(slide, selectedIds);
        var original = s.Boxes.OrderBy(b => b.Id).ToArray();
        var boxes = original.ToArray();
        var fixedBox = boxes.Select(b => Verifier.Immovable(b, s) || b.W <= 0 || b.H <= 0).ToArray();
        double stepX = Math.Min(8, s.Width / Math.Max(1, c.GridCols));
        double stepY = Math.Min(8, s.Height / Math.Max(1, c.GridRows));
        if (stepX <= 0 || stepY <= 0) return Plan.Empty;

        // A later move can clear a blocked guide. Reach a fixed point before
        // returning any edits, with a small bound on both passes and travel.
        for (int pass = 0; pass < 12; pass++)
        {
            bool changed = false;
            for (int i = 0; i < boxes.Length; i++)
            {
                if (fixedBox[i]) continue;
                var before = boxes[i];
                if (before.W <= s.Width - c.MarginLeft - c.MarginRight && before.H <= s.Height - c.MarginTop - c.MarginBottom)
                {
                    var clamped = before with {
                        X = Math.Clamp(before.X, c.MarginLeft, s.Width - c.MarginRight - before.W),
                        Y = Math.Clamp(before.Y, c.MarginTop, s.Height - c.MarginBottom - before.H),
                    };
                    if (clamped != before && Math.Abs(clamped.X - before.X) <= Magnet &&
                        Math.Abs(clamped.Y - before.Y) <= Magnet && Safe(i, clamped)) boxes[i] = clamped;
                }
                boxes[i] = Align(i, horizontal: true);
                boxes[i] = Align(i, horizontal: false);
                changed |= before != boxes[i];
            }
            if (!changed)
                return PlanOps.Diff(s, s with { Boxes = boxes });
            if (boxes.Where((b, i) => Math.Abs(b.X - original[i].X) > Magnet + Eps ||
                Math.Abs(b.Y - original[i].Y) > Magnet + Eps).Any()) break;
        }
        return Plan.Empty;

        bool Safe(int index, ShapeBox candidate)
        {
            var box = boxes[index];
            if (candidate.X < c.MarginLeft - Eps || candidate.Y < c.MarginTop - Eps ||
                candidate.Right > s.Width - c.MarginRight + Eps || candidate.Bottom > s.Height - c.MarginBottom + Eps) return false;
            for (int j = 0; j < boxes.Length; j++)
            {
                if (j == index || Verifier.IsBackdrop(boxes[j], s)) continue;
                if (Verifier.Separation(candidate, boxes[j]) < -Eps && Verifier.Separation(box, boxes[j]) >= -Eps) return false;
            }
            return true;
        }

        ShapeBox Align(int index, bool horizontal)
        {
            var box = boxes[index];
            double Pos(ShapeBox b) => horizontal ? b.X : b.Y;
            double Size(ShapeBox b) => horizontal ? b.W : b.H;
            double At(ShapeBox b, int edge) => Pos(b) + edge * Size(b) / 2;
            double current = Pos(box), step = horizontal ? stepX : stepY;
            double min = horizontal ? c.MarginLeft : c.MarginTop;
            double max = horizontal ? s.Width - c.MarginRight - box.W : s.Height - c.MarginBottom - box.H;
            if (min > max) return box;

            var guides = new List<(int Priority, double Delta, int Id, int Edge)>();
            for (int j = 0; j < boxes.Length; j++)
            {
                if (j == index || (!fixedBox[j] && j > index) || Verifier.IsBackdrop(boxes[j], s)) continue;
                var guide = boxes[j];
                double gap = horizontal ? Math.Max(guide.Y - box.Bottom, box.Y - guide.Bottom)
                    : Math.Max(guide.X - box.Right, box.X - guide.Right);
                if (!fixedBox[j] && gap > NeighborGap) continue;
                for (int edge = 0; edge < 3; edge++)
                {
                    double delta = At(boxes[j], edge) - At(box, edge);
                    if (Math.Abs(delta) <= Magnet + Eps) guides.Add((fixedBox[j] ? 0 : 1, delta, boxes[j].Id, edge));
                }
            }
            foreach (var guide in guides.OrderBy(g => g.Priority).ThenBy(g => Math.Abs(g.Delta)).ThenBy(g => g.Id).ThenBy(g => g.Edge))
                if (Candidate(current + guide.Delta) is { } match) return match;
            return Candidate(Math.Clamp(Math.Round(current / step) * step, min, max)) ?? box;

            ShapeBox? Candidate(double position)
            {
                if (position < min - Eps || position > max + Eps) return null;
                if (Math.Abs(position - current) <= Eps) return box;
                var candidate = horizontal ? box with { X = position } : box with { Y = position };
                return Safe(index, candidate) ? candidate : null;
            }
        }
    }
}
