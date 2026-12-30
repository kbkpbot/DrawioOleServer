using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Xml.Linq;
using Svg;

namespace DrawioOleServer
{
    public sealed class PreviewResult
    {
        public byte[] Emf;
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
                            return new PreviewResult { Emf = emf, IsVector = true };
                    }
                }
            }
            catch (Exception ex) { Program.LogWrite("SVG vector conversion failed, using PNG fallback: " + ex.Message); }

            if (pngFallback == null || pngFallback.Length == 0) pngFallback = CreateBlankPng();
            int pw = Math.Max(1, (int)Math.Round(extentHimetric.cx * 96.0 / 2540.0));
            int ph = Math.Max(1, (int)Math.Round(extentHimetric.cy * 96.0 / 2540.0));
            return new PreviewResult { Emf = PngToEmf(pngFallback, pw, ph), IsVector = false };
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
