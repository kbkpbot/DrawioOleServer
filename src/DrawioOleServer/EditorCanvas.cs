using System;

namespace DrawioOleServer
{
    // Derives the OLE object's natural size from the draw.io content bounds and
    // preserves that aspect ratio when the container renders into an arbitrary box.
    static class EditorCanvas
    {
        public const double DefaultDpi = 96.0;
        public const double HimetricPerInch = 2540.0;
        public const int MarginPx = 8;
        public const int MinHimetric = 2000;
        public const int MaxHimetric = 40000;
        public static readonly Native.SIZE DefaultExtent = new Native.SIZE { cx = 10000, cy = 6000 };

        public static Native.SIZE ExtentFromBoundsPx(double widthPx, double heightPx)
        {
            if (!FinitePositive(widthPx) || !FinitePositive(heightPx)) return DefaultExtent;
            double scale = HimetricPerInch / DefaultDpi;
            double w = Clamp((widthPx + 2 * MarginPx) * scale);
            double h = Clamp((heightPx + 2 * MarginPx) * scale);
            return new Native.SIZE { cx = (int)Math.Round(w), cy = (int)Math.Round(h) };
        }

        public static Native.RECT FitInside(Native.RECT box, int contentW, int contentH)
        {
            int bw = Math.Max(1, box.right - box.left), bh = Math.Max(1, box.bottom - box.top);
            if (contentW <= 0 || contentH <= 0)
                return box;
            double scale = Math.Min((double)bw / contentW, (double)bh / contentH);
            int w = Math.Max(1, (int)Math.Round(contentW * scale));
            int h = Math.Max(1, (int)Math.Round(contentH * scale));
            int left = box.left + (bw - w) / 2;
            int top = box.top + (bh - h) / 2;
            return new Native.RECT { left = left, top = top, right = left + w, bottom = top + h };
        }

        static bool FinitePositive(double v)
        {
            return v > 0 && !double.IsNaN(v) && !double.IsInfinity(v);
        }

        static double Clamp(double v)
        {
            if (v < MinHimetric) return MinHimetric;
            if (v > MaxHimetric) return MaxHimetric;
            return v;
        }
    }
}
