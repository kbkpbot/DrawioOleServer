using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Xml.Linq;
using Svg;

namespace DrawioOleServer
{
    public sealed class PreviewResult
    {
        public byte[] Emf;
        public byte[] Wmf;
        public bool IsVector;
        public int WidthPx;
        public int HeightPx;
    }

    public interface IPreviewConverter
    {
        PreviewResult Convert(string svg, byte[] pngFallback, Native.SIZE extentHimetric);
    }

    public static class PreviewSelfCheck
    {
        public static void VerifyDependencies()
        {
            Check("Svg");
            Check("ExCSS");
            Check("System.Memory, Version=4.0.1.2");
            Check("System.Runtime.CompilerServices.Unsafe, Version=4.0.4.1");
            Check("System.Numerics.Vectors, Version=4.1.4.0");
        }

        static void Check(string assemblyName)
        {
            try { Assembly.Load(assemblyName); }
            catch (Exception ex) { throw new InvalidOperationException("Missing preview dependency [" + assemblyName + "]: " + ex.Message, ex); }
        }
    }

    public sealed class SvgNetPreviewConverter : IPreviewConverter
    {
        public PreviewResult Convert(string svg, byte[] pngFallback, Native.SIZE extentHimetric)
        {
            try
            {
                if (!string.IsNullOrWhiteSpace(svg))
                {
                    int w, h;
                    SvgDocument doc = PreprocessSvg(svg, out w, out h);
                    if (doc != null && w > 0 && h > 0)
                    {
                        byte[] emf = RenderSvgToEmf(doc, w, h);
                        if (emf != null && emf.Length > 0)
                            return new PreviewResult { Emf = emf, Wmf = EmfToWmf(emf, w, h), IsVector = true,
                                WidthPx = w, HeightPx = h };
                    }
                }
            }
            catch (Exception ex) { Program.LogWrite("SVG vector conversion failed, using PNG fallback: " + ex.Message); }

            if (pngFallback == null || pngFallback.Length == 0) pngFallback = CreateBlankPng();
            int pw = Math.Max(1, (int)Math.Round(extentHimetric.cx * 96.0 / 2540.0));
            int ph = Math.Max(1, (int)Math.Round(extentHimetric.cy * 96.0 / 2540.0));
            byte[] fallbackEmf = PngToEmf(pngFallback, pw, ph);
            return new PreviewResult { Emf = fallbackEmf, Wmf = EmfToWmf(fallbackEmf, pw, ph), IsVector = false,
                WidthPx = pw, HeightPx = ph };
        }

        public static string XmlToSvg(string diagramXml)
        {
            string xml = OleStorage.UnwrapDiagramXml(diagramXml);
            var doc = XDocument.Parse(xml);
            var cells = doc.Descendants().Where(e => e.Name.LocalName == "mxCell").ToList();
            var verts = new Dictionary<string, double[]>();
            var outSvg = new StringBuilder();
            double minX = 0, minY = 0, maxX = 200, maxY = 100;
            var inv = System.Globalization.CultureInfo.InvariantCulture;

            foreach (var cell in cells)
            {
                if ((string)cell.Attribute("vertex") != "1") continue;
                var geo = cell.Elements().FirstOrDefault(e => e.Name.LocalName == "mxGeometry");
                if (geo == null) continue;
                double x = Num(geo.Attribute("x"), 0), y = Num(geo.Attribute("y"), 0);
                double w = Num(geo.Attribute("width"), 120), h = Num(geo.Attribute("height"), 60);
                string id = (string)cell.Attribute("id");
                if (!string.IsNullOrEmpty(id)) verts[id] = new[] { x, y, w, h };
            }

            // Preserve the original mxCell document order so background shapes stay behind edges,
            // matching draw.io's own SVG z-order.
            foreach (var cell in cells)
            {
                var geo = cell.Elements().FirstOrDefault(e => e.Name.LocalName == "mxGeometry");
                if (geo == null) continue;
                if ((string)cell.Attribute("vertex") == "1")
                {
                    double x = Num(geo.Attribute("x"), 0), y = Num(geo.Attribute("y"), 0);
                    double w = Num(geo.Attribute("width"), 120), h = Num(geo.Attribute("height"), 60);
                    minX = Math.Min(minX, x - 10); minY = Math.Min(minY, y - 10);
                    maxX = Math.Max(maxX, x + w + 10); maxY = Math.Max(maxY, y + h + 10);
                    string style = (string)cell.Attribute("style") ?? "";
                    string value = (string)cell.Attribute("value") ?? "";
                    string fill = System.Security.SecurityElement.Escape(GetStyle(style, "fillColor", "#dae8fc"));
                    string stroke = System.Security.SecurityElement.Escape(GetStyle(style, "strokeColor", "#6c8ebf"));
                    double sw = Num(GetStyle(style, "strokeWidth", "1"), 1);
                    string rx = "";
                    if (style.Contains("rounded=1"))
                    {
                        double arc = Num(GetStyle(style, "arcSize", "15"), 15);
                        double r = Math.Min(w, h) * Math.Min(100, arc) / 100.0;
                        if (r < 1) r = 8;
                        rx = " rx=\"" + r.ToString(inv) + "\" ry=\"" + r.ToString(inv) + "\"";
                    }
                    outSvg.Append("<g><rect x=\"").Append(x.ToString(inv)).Append("\" y=\"").Append(y.ToString(inv))
                      .Append("\" width=\"").Append(w.ToString(inv)).Append("\" height=\"").Append(h.ToString(inv))
                      .Append("\"").Append(rx).Append(" fill=\"").Append(fill)
                      .Append("\" stroke=\"").Append(stroke).Append("\" stroke-width=\"").Append(sw.ToString(inv)).Append("\"/>");
                    if (!string.IsNullOrEmpty(value))
                    {
                        double fs = Num(GetStyle(style, "fontSize", "12"), 12);
                        string font = GetStyle(style, "fontFamily", "Helvetica");
                        string textColor = IsDark(fill) ? "#ffffff" : "#000000";
                        outSvg.Append("<text x=\"").Append((x + w / 2).ToString(inv)).Append("\" y=\"")
                          .Append((y + h / 2 + fs * 0.35).ToString(inv))
                          .Append("\" fill=\"").Append(textColor).Append("\" font-family=\"").Append(System.Security.SecurityElement.Escape(font))
                          .Append("\" font-size=\"").Append(fs.ToString(inv)).Append("px\" text-anchor=\"middle\">")
                          .Append(System.Security.SecurityElement.Escape(value)).Append("</text>");
                    }
                    outSvg.Append("</g>");
                }
                else if ((string)cell.Attribute("edge") == "1")
                {
                    double[] start = null, end = null;
                    var sp = geo.Elements().FirstOrDefault(e => (string)e.Attribute("as") == "sourcePoint");
                    var tp = geo.Elements().FirstOrDefault(e => (string)e.Attribute("as") == "targetPoint");
                    if (sp != null) start = new[] { Num(sp.Attribute("x"), 0), Num(sp.Attribute("y"), 0) };
                    if (tp != null) end = new[] { Num(tp.Attribute("x"), 0), Num(tp.Attribute("y"), 0) };
                    double[] sv, tv;
                    if (start == null && verts.TryGetValue((string)cell.Attribute("source") ?? "", out sv))
                        start = new[] { sv[0] + sv[2] / 2, sv[1] + sv[3] / 2 };
                    if (end == null && verts.TryGetValue((string)cell.Attribute("target") ?? "", out tv))
                        end = new[] { tv[0] + tv[2] / 2, tv[1] + tv[3] / 2 };
                    var points = new List<double[]>();
                    if (start != null) points.Add(start);
                    var arr = geo.Elements().FirstOrDefault(e => (string)e.Attribute("as") == "points");
                    if (arr != null)
                        foreach (var pt in arr.Elements().Where(e => e.Name.LocalName == "mxPoint"))
                        {
                            var p = new[] { Num(pt.Attribute("x"), 0), Num(pt.Attribute("y"), 0) };
                            points.Add(p);
                            minX = Math.Min(minX, p[0] - 10); minY = Math.Min(minY, p[1] - 10);
                            maxX = Math.Max(maxX, p[0] + 10); maxY = Math.Max(maxY, p[1] + 10);
                        }
                    if (end != null) points.Add(end);
                    if (points.Count < 2) continue;
                    string style = (string)cell.Attribute("style") ?? "";
                    string stroke = System.Security.SecurityElement.Escape(GetStyle(style, "strokeColor", "#231f20"));
                    double sw = Num(GetStyle(style, "strokeWidth", "1.5"), 1.5);
                    outSvg.Append("<path d=\"").Append(RoundedPath(points, 10, inv))
                      .Append("\" fill=\"none\" stroke=\"").Append(stroke)
                      .Append("\" stroke-width=\"").Append(sw.ToString(inv)).Append("\"/>");
                }
            }

            double vw = Math.Max(1, maxX - minX), vh = Math.Max(1, maxY - minY);
            return "<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"" + (int)Math.Ceiling(vw) +
                "px\" height=\"" + (int)Math.Ceiling(vh) + "px\" viewBox=\"" +
                minX.ToString(inv) + " " + minY.ToString(inv) + " " + vw.ToString(inv) + " " + vh.ToString(inv) +
                "\">" + outSvg + "</svg>";
        }

        static string RoundedPath(List<double[]> p, double radius, System.Globalization.CultureInfo inv)
        {
            var d = new StringBuilder("M ").Append(p[0][0].ToString(inv)).Append(' ').Append(p[0][1].ToString(inv));
            for (int i = 1; i < p.Count - 1; i++)
            {
                double[] a = p[i - 1], b = p[i], c = p[i + 1];
                double d1 = Math.Sqrt((b[0] - a[0]) * (b[0] - a[0]) + (b[1] - a[1]) * (b[1] - a[1]));
                double d2 = Math.Sqrt((c[0] - b[0]) * (c[0] - b[0]) + (c[1] - b[1]) * (c[1] - b[1]));
                double r = Math.Min(radius, Math.Min(d1 / 2, d2 / 2));
                if (r < 0.5 || d1 < 0.001 || d2 < 0.001)
                {
                    d.Append(" L ").Append(b[0].ToString(inv)).Append(' ').Append(b[1].ToString(inv));
                    continue;
                }
                double ax = b[0] - r * (b[0] - a[0]) / d1, ay = b[1] - r * (b[1] - a[1]) / d1;
                double bx = b[0] + r * (c[0] - b[0]) / d2, by = b[1] + r * (c[1] - b[1]) / d2;
                d.Append(" L ").Append(ax.ToString(inv)).Append(' ').Append(ay.ToString(inv))
                 .Append(" Q ").Append(b[0].ToString(inv)).Append(' ').Append(b[1].ToString(inv))
                 .Append(' ').Append(bx.ToString(inv)).Append(' ').Append(by.ToString(inv));
            }
            var last = p[p.Count - 1];
            return d.Append(" L ").Append(last[0].ToString(inv)).Append(' ').Append(last[1].ToString(inv)).ToString();
        }

        static bool IsDark(string color)
        {
            if (string.IsNullOrEmpty(color) || !color.StartsWith("#") || color.Length < 7) return false;
            int r, g, b;
            if (!int.TryParse(color.Substring(1, 2), System.Globalization.NumberStyles.HexNumber, null, out r) ||
                !int.TryParse(color.Substring(3, 2), System.Globalization.NumberStyles.HexNumber, null, out g) ||
                !int.TryParse(color.Substring(5, 2), System.Globalization.NumberStyles.HexNumber, null, out b))
                return false;
            return (0.299 * r + 0.587 * g + 0.114 * b) < 130;
        }

        static double Num(XAttribute attr, double fallback)
        {
            return attr == null ? fallback : Num(attr.Value, fallback);
        }

        static double Num(string text, double fallback)
        {
            if (text == null) return fallback;
            double v;
            return double.TryParse(text, System.Globalization.NumberStyles.Float,
                System.Globalization.CultureInfo.InvariantCulture, out v) ? v : fallback;
        }

        static string GetStyle(string style, string key, string fallback)
        {
            foreach (var part in style.Split(';'))
            {
                int i = part.IndexOf('=');
                if (i > 0 && part.Substring(0, i).Trim() == key) return part.Substring(i + 1).Trim();
            }
            return fallback;
        }

        public static SvgDocument PreprocessSvg(string svg, out int width, out int height)
        {
            width = 0; height = 0;
            XDocument xdoc = XDocument.Parse(svg);
            foreach (var node in xdoc.Descendants().Where(e => e.Name.LocalName == "foreignObject").ToList())
                node.Remove();
            foreach (var sw in xdoc.Descendants().Where(e => e.Name.LocalName == "switch" && e.Value.Contains("Text is not SVG")).ToList())
                sw.Remove();
            var root = xdoc.Root;
            if (root == null) return null;
            double minX = 0, minY = 0;
            var vb = root.Attribute("viewBox");
            if (vb != null)
            {
                string[] parts = vb.Value.Split(new[] { ' ', ',' }, StringSplitOptions.RemoveEmptyEntries);
                double vx, vy, vw, vh;
                if (parts.Length == 4 &&
                    double.TryParse(parts[0], System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out vx) &&
                    double.TryParse(parts[1], System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out vy) &&
                    double.TryParse(parts[2], System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out vw) &&
                    double.TryParse(parts[3], System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out vh) &&
                    vw > 0 && vh > 0)
                {
                    minX = vx; minY = vy;
                    width = (int)Math.Ceiling(vw);
                    height = (int)Math.Ceiling(vh);
                }
            }
            if (width <= 0 || height <= 0)
            {
                string wstr = root.Attribute("width") != null ? root.Attribute("width").Value : "";
                string hstr = root.Attribute("height") != null ? root.Attribute("height").Value : "";
                int.TryParse(wstr.Replace("px", ""), out width);
                int.TryParse(hstr.Replace("px", ""), out height);
            }
            if (width <= 0 || height <= 0) return null;
            SvgDocument doc = SvgDocument.FromSvg<SvgDocument>(xdoc.ToString());
            doc.Width = new SvgUnit(SvgUnitType.Pixel, width);
            doc.Height = new SvgUnit(SvgUnitType.Pixel, height);
            doc.ViewBox = new SvgViewBox((float)minX, (float)minY, width, height);
            return doc;
        }

        static byte[] CreateEmfBytes(Action<Graphics> draw, int w, int h)
        {
            using (var refBmp = new Bitmap(1, 1))
            using (Graphics refG = Graphics.FromImage(refBmp))
            using (var ms = new MemoryStream())
            {
                IntPtr hdc = refG.GetHdc();
                IntPtr hemf = IntPtr.Zero;
                try
                {
                    using (Metafile mf = new Metafile(ms, hdc, new Rectangle(0, 0, w, h), MetafileFrameUnit.Pixel, EmfType.EmfOnly))
                    {
                        refG.ReleaseHdc();
                        hdc = IntPtr.Zero;
                        using (Graphics g = Graphics.FromImage(mf)) draw(g);
                        hemf = mf.GetHenhmetafile();
                    }
                    uint size = Native.GetEnhMetaFileBits(hemf, 0, null);
                    byte[] bytes = new byte[size];
                    Native.GetEnhMetaFileBits(hemf, size, bytes);
                    return bytes;
                }
                finally
                {
                    if (hdc != IntPtr.Zero) refG.ReleaseHdc();
                    if (hemf != IntPtr.Zero) Native.DeleteEnhMetaFile(hemf);
                }
            }
        }

        static byte[] RenderSvgToEmf(SvgDocument doc, int w, int h)
        {
            return CreateEmfBytes(g => doc.Draw(g, new SizeF(w, h)), w, h);
        }

        public static byte[] PngToEmf(byte[] png, int w, int h)
        {
            using (var ms = new MemoryStream(png))
            using (Image img = Image.FromStream(ms))
                return CreateEmfBytes(g => {
                    g.Clear(Color.White);
                    g.DrawImage(img, new Rectangle(0, 0, w, h));
                }, w, h);
        }

        delegate int EnumEnhMetaFileProc(IntPtr hdc, IntPtr lpHandletable, IntPtr lpEmr, int cHandles, IntPtr lParam);

        [DllImport("gdi32.dll")] static extern bool EnumEnhMetaFile(IntPtr hdc, IntPtr hemf, EnumEnhMetaFileProc proc, IntPtr lParam, ref Native.RECT lpRect);
        [DllImport("gdi32.dll")] static extern bool PlayEnhMetaFileRecord(IntPtr hdc, IntPtr lpHandletable, IntPtr lpEMR, uint cHandletables);
        [DllImport("gdi32.dll")] static extern uint GetMetaFileBitsEx(IntPtr hmf, uint cbBuffer, byte[] lpvData);
        [DllImport("gdi32.dll")] static extern bool DeleteMetaFile(IntPtr hmf);
        [DllImport("gdi32.dll")] static extern IntPtr SetMetaFileBitsEx(uint cbBuffer, byte[] lpData);

        public static byte[] EmfToWmf(byte[] emf, int w, int h)
        {
            IntPtr hemf = Native.SetEnhMetaFileBits((uint)emf.Length, emf);
            if (hemf == IntPtr.Zero) return new byte[0];
            try
            {
                IntPtr hdcMeta = Native.CreateMetaFile(null);
                if (hdcMeta == IntPtr.Zero) return new byte[0];
                bool closed = false;
                try
                {
                    Native.SetMapMode(hdcMeta, 8 /*MM_ANISOTROPIC*/);
                    Native.SetWindowExtEx(hdcMeta, w, h, IntPtr.Zero);
                    Native.SetViewportExtEx(hdcMeta, w, h, IntPtr.Zero);
                    var rc = new Native.RECT { left = 0, top = 0, right = w, bottom = h };
                    EnumEnhMetaFileProc proc = (hdc, ht, emr, cHandles, lParam) => {
                        try { PlayEnhMetaFileRecord(hdcMeta, ht, emr, (uint)cHandles); } catch { }
                        return 1;
                    };
                    bool ok = EnumEnhMetaFile(IntPtr.Zero, hemf, proc, hdcMeta, ref rc);
                    IntPtr hmf = Native.CloseMetaFile(hdcMeta);
                    closed = true;
                    if (hmf == IntPtr.Zero) return new byte[0];
                    try
                    {
                        uint size = GetMetaFileBitsEx(hmf, 0, null);
                        byte[] result = new byte[size];
                        if (size > 0) GetMetaFileBitsEx(hmf, size, result);
                        Program.LogWrite("EmfToWmf enum=" + ok + " wmf=" + size);
                        return result;
                    }
                    finally { DeleteMetaFile(hmf); }
                }
                finally { if (!closed) Native.DeleteDC(hdcMeta); }
            }
            finally { Native.DeleteEnhMetaFile(hemf); }
        }

        public static IntPtr BuildMetafilePict(byte[] wmf, Native.SIZE extentHimetric)
        {
            int w = Math.Max(1, (int)Math.Round(extentHimetric.cx * 96.0 / 2540.0));
            int h = Math.Max(1, (int)Math.Round(extentHimetric.cy * 96.0 / 2540.0));
            IntPtr hmf = SetMetaFileBitsEx((uint)wmf.Length, wmf);
            if (hmf == IntPtr.Zero) return IntPtr.Zero;
            IntPtr hg = Native.GlobalAlloc(0x0002, new UIntPtr((uint)Marshal.SizeOf(typeof(Native.METAFILEPICT))));
            if (hg == IntPtr.Zero) { DeleteMetaFile(hmf); return IntPtr.Zero; }
            IntPtr p = Native.GlobalLock(hg);
            if (p == IntPtr.Zero) { Native.GlobalFree(hg); DeleteMetaFile(hmf); return IntPtr.Zero; }
            try
            {
                Marshal.StructureToPtr(new Native.METAFILEPICT {
                    mm = 8, xExt = (int)(w * 2540.0 / 96.0), yExt = (int)(h * 2540.0 / 96.0), hMF = hmf
                }, p, false);
            }
            finally { Native.GlobalUnlock(hg); }
            return hg;
        }

        static byte[] CreateBlankPng()
        {
            using (var ms = new MemoryStream())
            using (var b = new Bitmap(64, 64))
            using (Graphics g = Graphics.FromImage(b))
            {
                g.Clear(Color.White);
                b.Save(ms, ImageFormat.Png);
                return ms.ToArray();
            }
        }
    }
}
