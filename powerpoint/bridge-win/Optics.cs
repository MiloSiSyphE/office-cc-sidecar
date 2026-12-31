using System.Runtime.InteropServices;

/// <summary>Visible support and first moment of a shape, in slide points.</summary>
internal static class Optics
{
    internal readonly record struct Box(double X, double Y, double W, double H)
    {
        public double Right => X + W;
        public double Bottom => Y + H;
        public double Cx => X + W / 2;
        public double Cy => Y + H / 2;
        public Box Rotated(double degrees)
        {
            double a = Math.PI * degrees / 180, c = Math.Abs(Math.Cos(a)), s = Math.Abs(Math.Sin(a));
            double w = W * c + H * s, h = W * s + H * c;
            return new(Cx - w / 2, Cy - h / 2, w, h);
        }
    }
    internal readonly record struct Mark(Box Bounds, double Cx, double Cy, string Source)
    {
        public static Mark Rect(Box box, string source) => new(box, box.Cx, box.Cy, source);
    }

    // Alpha measures coverage rather than only dark pixels, so white icons still register.
    // For flattened images infer the matte only when all corners and >90% of the perimeter agree.
    internal static Mark? Measure(byte[] bgra, int w, int h, Box frame, double cutoff, bool detectMatte)
    {
        if (w <= 0 || h <= 0 || bgra.Length != (long)w * h * 4) throw new ArgumentException("无效的像素缓冲区。");
        int Distance(int p) => Math.Max(Math.Abs(bgra[p] - bgra[0]),
            Math.Max(Math.Abs(bgra[p + 1] - bgra[1]), Math.Abs(bgra[p + 2] - bgra[2])));
        bool Same(int p) => bgra[p + 3] >= 247 && Distance(p) <= 12;
        bool matte = detectMatte && w >= 3 && h >= 3 && Same(0) && Same((w - 1) * 4)
            && Same((h - 1) * w * 4) && Same((h * w - 1) * 4);
        if (matte)
        {
            int matching = 0, total = (w + h) * 2 - 4;
            for (int i = 0; i < w; i++)
            {
                if (Same(i * 4)) matching++;
                if (Same((w * (h - 1) + i) * 4)) matching++;
            }
            for (int j = 1; j < h - 1; j++)
            {
                if (Same(j * w * 4)) matching++;
                if (Same((j * w + w - 1) * 4)) matching++;
            }
            matte = matching >= total * .9;
        }
        int xMin = w, xMax = -1, yMin = h, yMax = -1;
        double sum = 0, sx = 0, sy = 0;
        for (int y = 0, p = 0; y < h; y++)
        for (int x = 0; x < w; x++, p += 4)
        {
            double weight = bgra[p + 3] / 255d;
            if (matte) weight *= Math.Clamp((Distance(p) - 12) / 80d, 0, 1);
            if (weight <= 0 || weight < cutoff) continue;
            xMin = Math.Min(xMin, x); xMax = Math.Max(xMax, x);
            yMin = Math.Min(yMin, y); yMax = Math.Max(yMax, y);
            sum += weight; sx += weight * (x + .5); sy += weight * (y + .5);
        }
        if (sum < .001) return null;
        double ux = frame.W / w, uy = frame.H / h;
        return new(new(frame.X + xMin * ux, frame.Y + yMin * uy,
                       (xMax - xMin + 1) * ux, (yMax - yMin + 1) * uy),
                   frame.X + sx / sum * ux, frame.Y + sy / sum * uy, matte ? "PNG 去底色" : "PNG 透明度");
    }

    // Use the Windows inbox GDI+ decoder. Lock a straight-alpha ARGB surface and
    // copy scanlines in logical order. No System.Drawing or Office PIA dependency.
    [StructLayout(LayoutKind.Sequential)]
    private struct Init { public uint Version; public IntPtr Callback; public int Background, Codecs; }
    [StructLayout(LayoutKind.Sequential)]
    private struct Rect { public int X, Y, W, H; }
    [StructLayout(LayoutKind.Sequential)]
    private struct BitmapData
    {
        public int Width, Height, Stride, Format;
        public IntPtr Scan0, Reserved;
    }
    private const string Dll = "gdiplus.dll";
    [DllImport(Dll)] private static extern int GdiplusStartup(out UIntPtr token, ref Init init, IntPtr output);
    [DllImport(Dll)] private static extern void GdiplusShutdown(UIntPtr token);
    [DllImport(Dll, ExactSpelling = true, CharSet = CharSet.Unicode)]
    private static extern int GdipLoadImageFromFile(string path, out IntPtr image);
    [DllImport(Dll)] private static extern int GdipDisposeImage(IntPtr image);
    [DllImport(Dll)] private static extern int GdipGetImageWidth(IntPtr image, out int width);
    [DllImport(Dll)] private static extern int GdipGetImageHeight(IntPtr image, out int height);
    [DllImport(Dll)] private static extern int GdipBitmapLockBits(IntPtr bitmap, ref Rect rect, int flags, int format, out BitmapData data);
    [DllImport(Dll)] private static extern int GdipBitmapUnlockBits(IntPtr bitmap, ref BitmapData data);

    internal static Mark? Read(string path, Box box, double cutoff, bool detectMatte)
    {
        if (!OperatingSystem.IsWindows()) return null;
        var input = new Init { Version = 1, Codecs = 1 };
        if (GdiplusStartup(out UIntPtr token, ref input, IntPtr.Zero) != 0) return null;
        IntPtr image = IntPtr.Zero;
        try
        {
            if (GdipLoadImageFromFile(path, out image) != 0 || image == IntPtr.Zero ||
                GdipGetImageWidth(image, out int w) != 0 || GdipGetImageHeight(image, out int h) != 0 ||
                w < 1 || h < 1 || (long)w * h > 12_000_000) return null;
            var rect = new Rect { W = w, H = h };
            if (GdipBitmapLockBits(image, ref rect, 1, 0x26200A, out BitmapData data) != 0) return null;
            try
            {
                var pixels = new byte[4 * w * h];
                for (int y = 0; y < h; y++)
                    Marshal.Copy(IntPtr.Add(data.Scan0, y * data.Stride), pixels, y * w * 4, w * 4);
                return Measure(pixels, w, h, box, cutoff, detectMatte);
            }
            finally { GdipBitmapUnlockBits(image, ref data); }
        }
        finally
        {
            if (image != IntPtr.Zero) GdipDisposeImage(image);
            GdiplusShutdown(token);
        }
    }
}
