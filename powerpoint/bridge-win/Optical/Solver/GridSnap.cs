/// <summary>
/// Fast Pass. Snaps shape edges to a GridCols x GridRows grid laid over the whole slide (24x16 by default),
/// inside the safe margins. Position and size only; fonts are never touched. Idempotent because every
/// output edge is k * cell and re-rounding k * cell returns k.
/// </summary>
internal static class GridSnap
{
    const double Eps = 1e-6;
    // Documents store EMU (1/12700 pt) or float32, so a value that round-trips is "unchanged" within 0.01 pt.
    const double Moved = 0.01;

    public static Plan Snap(Slide2D s, Constraints c)
    {
        int cols = Math.Max(1, c.GridCols), rows = Math.Max(1, c.GridRows);
        double cw = s.Width / cols, ch = s.Height / rows;
        int xMin = (int)Math.Ceiling(c.MarginLeft / cw - Eps), xMax = (int)Math.Floor((s.Width - c.MarginRight) / cw + Eps);
        int yMin = (int)Math.Ceiling(c.MarginTop / ch - Eps), yMax = (int)Math.Floor((s.Height - c.MarginBottom) / ch + Eps);
        if (xMax <= xMin || yMax <= yMin) return Plan.Empty;

        var cell = new Dictionary<int, (int x0, int y0, int x1, int y1)>();
        foreach (var b in s.Boxes)
        {
            if (Verifier.Immovable(b, s) || b.W <= 0 || b.H <= 0) continue;
            int x0 = Math.Clamp((int)Math.Round(b.X / cw), xMin, xMax - 1), x1 = Math.Clamp((int)Math.Round(b.Right / cw), x0 + 1, xMax);
            int y0 = Math.Clamp((int)Math.Round(b.Y / ch), yMin, yMax - 1), y1 = Math.Clamp((int)Math.Round(b.Bottom / ch), y0 + 1, yMax);
            cell[b.Id] = (x0, y0, x1, y1);
        }

        // Rounding must not create overlaps that were not there. Shrink the box on the positive side of the
        // original separation axis (later in reading order), falling back to the negative side.
        var order = s.Boxes.Where(b => cell.ContainsKey(b.Id)).OrderBy(b => b.Y).ThenBy(b => b.X).ThenBy(b => b.Id).ToList();
        for (int i = 0; i < order.Count; i++)
            for (int j = i + 1; j < order.Count; j++)
            {
                ShapeBox a = order[i], d = order[j];
                if (Verifier.Separation(a, d) < 0 || Verifier.Contains(a, d) || Verifier.Contains(d, a)) continue;
                var ca = cell[a.Id]; var cd = cell[d.Id];
                if (ca.x0 >= cd.x1 || cd.x0 >= ca.x1 || ca.y0 >= cd.y1 || cd.y0 >= ca.y1) continue;
                bool xAxis = Math.Max(d.X - a.Right, a.X - d.Right) >= Math.Max(d.Y - a.Bottom, a.Y - d.Bottom);
                int id = xAxis ? (d.X >= a.Right ? d.Id : a.Id) : (d.Y >= a.Bottom ? d.Id : a.Id);
                int other = id == d.Id ? a.Id : d.Id;
                var hi = cell[id]; var lo = cell[other];
                if (xAxis) hi.x0 = Math.Max(hi.x0, lo.x1); else hi.y0 = Math.Max(hi.y0, lo.y1);
                if (hi.x1 > hi.x0 && hi.y1 > hi.y0) { cell[id] = hi; continue; }
                hi = cell[id];
                if (xAxis) lo.x1 = Math.Min(lo.x1, hi.x0); else lo.y1 = Math.Min(lo.y1, hi.y0);
                if (lo.x1 > lo.x0 && lo.y1 > lo.y0) cell[other] = lo;
            }

        var moves = new List<Move>();
        foreach (var b in s.Boxes)
        {
            if (!cell.TryGetValue(b.Id, out var g)) continue;
            double x = g.x0 * cw, y = g.y0 * ch, w = (g.x1 - g.x0) * cw, h = (g.y1 - g.y0) * ch;
            if (Math.Abs(x - b.X) > Moved || Math.Abs(y - b.Y) > Moved || Math.Abs(w - b.W) > Moved || Math.Abs(h - b.H) > Moved)
                moves.Add(new Move(b.Id, x, y, w, h, 0));
        }
        return new Plan(moves);
    }
}
