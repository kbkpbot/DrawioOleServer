using System;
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
                            return new PreviewResult { Emf = emf, Wmf = EmfToWmf(emf, w, h), IsVector = true };
                    }
                }
            }
            catch (Exception ex) { Program.LogWrite("SVG vector conversion failed, using PNG fallback: " + ex.Message); }

            if (pngFallback == null || pngFallback.Length == 0) pngFallback = CreateBlankPng();
            int pw = Math.Max(1, (int)Math.Round(extentHimetric.cx * 96.0 / 2540.0));
            int ph = Math.Max(1, (int)Math.Round(extentHimetric.cy * 96.0 / 2540.0));
            byte[] fallbackEmf = PngToEmf(pngFallback, pw, ph);
            return new PreviewResult { Emf = fallbackEmf, Wmf = EmfToWmf(fallbackEmf, pw, ph), IsVector = false };
        }

        public static string XmlToSvg(string diagramXml)
        {
            string xml = OleStorage.UnwrapDiagramXml(diagramXml);
            var doc = XDocument.Parse(xml);
            var cells = doc.Descendants().Where(e => e.Name.LocalName == "mxCell").ToList();
            var sb = new StringBuilder();
            double minX = 0, minY = 0, maxX = 200, maxY = 100;
            foreach (var cell in cells)
            {
                string style = (string)cell.Attribute("style") ?? "";
                string value = (string)cell.Attribute("value") ?? "";
                var geo = cell.Elements().FirstOrDefault(e => e.Name.LocalName == "mxGeometry");
                if (geo == null || (string)cell.Attribute("vertex") != "1") continue;
                double x, y, w, h;
                if (!double.TryParse((string)geo.Attribute("x"), out x)) x = 0;
                if (!double.TryParse((string)geo.Attribute("y"), out y)) y = 0;
                if (!double.TryParse((string)geo.Attribute("width"), out w)) w = 120;
                if (!double.TryParse((string)geo.Attribute("height"), out h)) h = 60;
                minX = Math.Min(minX, x - 10); minY = Math.Min(minY, y - 10);
                maxX = Math.Max(maxX, x + w + 10); maxY = Math.Max(maxY, y + h + 10);
                string fill = GetStyle(style, "fillColor", "#dae8fc");
                string stroke = GetStyle(style, "strokeColor", "#6c8ebf");
                string rx = style.Contains("rounded=1") ? " rx=\"8\" ry=\"8\"" : "";
                sb.Append("<g><rect x=\"").Append(x).Append("\" y=\"").Append(y)
                  .Append("\" width=\"").Append(w).Append("\" height=\"").Append(h)
                  .Append("\"").Append(rx).Append(" fill=\"").Append(fill)
                  .Append("\" stroke=\"").Append(stroke).Append("\"/>");
                if (!string.IsNullOrEmpty(value))
                    sb.Append("<text x=\"").Append(x + w / 2).Append("\" y=\"").Append(y + h / 2 + 4)
                      .Append("\" fill=\"#000000\" font-family=\"Helvetica\" font-size=\"12px\" text-anchor=\"middle\">")
                      .Append(System.Security.SecurityElement.Escape(value)).Append("</text>");
                sb.Append("</g>");
            }
            double vw = Math.Max(1, maxX - minX), vh = Math.Max(1, maxY - minY);
            return "<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"" + (int)Math.Ceiling(vw) +
                "px\" height=\"" + (int)Math.Ceiling(vh) + "px\" viewBox=\"" +
                minX.ToString(System.Globalization.CultureInfo.InvariantCulture) + " " +
                minY.ToString(System.Globalization.CultureInfo.InvariantCulture) + " " +
                vw.ToString(System.Globalization.CultureInfo.InvariantCulture) + " " +
                vh.ToString(System.Globalization.CultureInfo.InvariantCulture) + "\">" + sb + "</svg>";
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
            var vb = root.Attribute("viewBox");
            if (vb != null)
            {
                string[] parts = vb.Value.Split(new[] { ' ', ',' }, StringSplitOptions.RemoveEmptyEntries);
                if (parts.Length == 4)
                {
                    width = (int)Math.Ceiling(double.Parse(parts[2], System.Globalization.CultureInfo.InvariantCulture));
                    height = (int)Math.Ceiling(double.Parse(parts[3], System.Globalization.CultureInfo.InvariantCulture));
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
            doc.ViewBox = new SvgViewBox(0, 0, width, height);
            return doc;
        }

        static byte[] RenderSvgToEmf(SvgDocument doc, int w, int h)
        {
            using (var refBmp = new Bitmap(1, 1))
            using (Graphics refG = Graphics.FromImage(refBmp))
            using (var ms = new MemoryStream())
            {
                IntPtr hdc = refG.GetHdc();
                IntPtr hemf;
                using (Metafile mf = new Metafile(ms, hdc, new Rectangle(0, 0, w, h), MetafileFrameUnit.Pixel, EmfType.EmfOnly))
                {
                    refG.ReleaseHdc();
                    hdc = IntPtr.Zero;
                    using (Graphics g = Graphics.FromImage(mf))
                    {
                        g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                        g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
                        doc.Draw(g, new SizeF(w, h));
                    }
                    hemf = mf.GetHenhmetafile();
                }
                if (hdc != IntPtr.Zero) refG.ReleaseHdc();
                uint size = Native.GetEnhMetaFileBits(hemf, 0, null);
                byte[] bytes = new byte[size];
                Native.GetEnhMetaFileBits(hemf, size, bytes);
                Native.DeleteEnhMetaFile(hemf);
                return bytes;
            }
        }

        public static byte[] PngToEmf(byte[] png, int w, int h)
        {
            using (var ms = new MemoryStream(png))
            using (Image img = Image.FromStream(ms))
            using (var refBmp = new Bitmap(1, 1))
            using (Graphics refG = Graphics.FromImage(refBmp))
            using (var outMs = new MemoryStream())
            {
                IntPtr hdc = refG.GetHdc();
                IntPtr hemf;
                using (Metafile mf = new Metafile(outMs, hdc, new Rectangle(0, 0, w, h), MetafileFrameUnit.Pixel, EmfType.EmfOnly))
                {
                    refG.ReleaseHdc();
                    hdc = IntPtr.Zero;
                    using (Graphics g = Graphics.FromImage(mf))
                    {
                        g.Clear(Color.White);
                        g.DrawImage(img, new Rectangle(0, 0, w, h));
                    }
                    hemf = mf.GetHenhmetafile();
                }
                if (hdc != IntPtr.Zero) refG.ReleaseHdc();
                uint size = Native.GetEnhMetaFileBits(hemf, 0, null);
                byte[] bytes = new byte[size];
                Native.GetEnhMetaFileBits(hemf, size, bytes);
                Native.DeleteEnhMetaFile(hemf);
                return bytes;
            }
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
                uint size = GetMetaFileBitsEx(hmf, 0, null);
                byte[] result = new byte[size];
                if (size > 0) GetMetaFileBitsEx(hmf, size, result);
                DeleteMetaFile(hmf);
                Program.LogWrite("EmfToWmf enum=" + ok + " wmf=" + size);
                return result;
            }
            finally { Native.DeleteEnhMetaFile(hemf); }
        }

        public static IntPtr BuildMetafilePict(byte[] wmf, Native.SIZE extentHimetric)
        {
            int w = Math.Max(1, (int)Math.Round(extentHimetric.cx * 96.0 / 2540.0));
            int h = Math.Max(1, (int)Math.Round(extentHimetric.cy * 96.0 / 2540.0));
            IntPtr hmf = SetMetaFileBitsEx((uint)wmf.Length, wmf);
            IntPtr hg = Native.GlobalAlloc(0x0002, new UIntPtr((uint)Marshal.SizeOf(typeof(Native.METAFILEPICT))));
            IntPtr p = Native.GlobalLock(hg);
            Marshal.StructureToPtr(new Native.METAFILEPICT {
                mm = 8, xExt = (int)(w * 2540.0 / 96.0), yExt = (int)(h * 2540.0 / 96.0), hMF = hmf
            }, p, false);
            Native.GlobalUnlock(hg);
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
