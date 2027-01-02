using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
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
            SvgNetPreviewConverter.RegisterLocalizedFonts();
        }

        static void Check(string assemblyName)
        {
            try { Assembly.Load(assemblyName); }
            catch (Exception ex) { throw new InvalidOperationException("Missing preview dependency [" + assemblyName + "]: " + ex.Message, ex); }
        }
    }

    public sealed class SvgNetPreviewConverter : IPreviewConverter
    {
        static bool s_fontsRegistered;
        static readonly object s_fontLock = new object();
        static string s_cjkFallback;
        static readonly HashSet<string> s_cjkFamilies = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        static readonly HashSet<string> s_cjkEnglishNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "Microsoft YaHei", "Microsoft YaHei Light", "Microsoft YaHei UI", "Microsoft YaHei UI Light",
            "Microsoft JhengHei", "Microsoft JhengHei Light", "Microsoft JhengHei UI", "Microsoft JhengHei UI Light",
            "SimSun", "NSimSun", "SimHei", "KaiTi", "FangSong", "DengXian", "DengXian Light",
            "MingLiU", "PMingLiU", "MingLiU-ExtB", "PMingLiU-ExtB", "MingLiU_HKSCS", "MingLiU_HKSCS-ExtB",
            "Yu Gothic", "Yu Gothic UI", "Yu Mincho", "MS Gothic", "MS Mincho", "Meiryo", "Meiryo UI",
            "Malgun Gothic", "Gulim", "STHeiti", "STSong", "STKaiti", "STFangsong", "STZhongsong",
            "STXihei", "STXinwei", "STCaiyun", "STHupo", "STXingkai", "STLiti", "FZYaoTi", "FZShuTi",
            "LiSu", "YouYuan", "Noto Sans SC", "Noto Sans TC", "Noto Serif SC", "Noto Serif TC",
            "Noto Sans CJK SC", "Noto Sans CJK TC", "Source Han Sans SC", "Source Han Serif SC",
            "PingFang SC", "PingFang TC", "Heiti SC", "Heiti TC", "Songti SC", "Kaiti SC",
            "Hiragino Sans GB", "WenQuanYi Micro Hei"
        };

        // Windows GDI+ exposes CJK font families under localized names (e.g. "微软雅黑") while
        // draw.io SVG uses Romanized names ("Microsoft YaHei"). SVG.NET 3.4.8 only ships Japanese
        // aliases in SvgFontManager.LocalizedFamilyNames, so unregistered Chinese names fall back
        // to Microsoft Sans Serif and lose bold glyphs. Build aliases from all installed families.
        public static void RegisterLocalizedFonts()
        {
            lock (s_fontLock)
            {
                if (s_fontsRegistered) return;
                s_fontsRegistered = true;
                s_cjkFamilies.Clear();
                s_cjkFallback = null;
                var aliases = SvgFontManager.LocalizedFamilyNames;
                var installed = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                string yaHei = null, jhengHei = null, simSun = null, kaiTi = null, simHei = null, dengXian = null;
                string arial = null, segoe = null, timesNewRoman = null, courierNew = null;
                foreach (FontFamily ff in FontFamily.Families)
                {
                    try
                    {
                        string native = ff.Name;
                        string english = ff.GetName(0x0409); // en-US
                        string simplified = ff.GetName(0x0804); // zh-CN
                        if (!string.IsNullOrEmpty(native)) installed.Add(native);
                        AddAlias(aliases, english, native);
                        AddAlias(aliases, simplified, native);
                        if (!string.IsNullOrEmpty(english) && s_cjkEnglishNames.Contains(english))
                        {
                            s_cjkFamilies.Add(native);
                            s_cjkFamilies.Add(english);
                            if (!string.IsNullOrEmpty(simplified)) s_cjkFamilies.Add(simplified);
                        }
                        if (english == "Microsoft YaHei") yaHei = native;
                        else if (english == "Microsoft JhengHei") jhengHei = native;
                        else if (english == "SimSun") simSun = native;
                        else if (english == "KaiTi") kaiTi = native;
                        else if (english == "SimHei") simHei = native;
                        else if (english == "DengXian") dengXian = native;
                        else if (english == "Arial") arial = native;
                        else if (english == "Segoe UI") segoe = native;
                        else if (english == "Times New Roman") timesNewRoman = native;
                        else if (english == "Courier New") courierNew = native;
                    }
                    catch { }
                }
                // Common macOS/Linux CJK names emitted by draw.io, mapped to available Windows fonts.
                string sans = yaHei ?? jhengHei ?? simSun ?? simHei ?? dengXian;
                if (!string.IsNullOrEmpty(yaHei)) s_cjkFallback = "Microsoft YaHei";
                else if (!string.IsNullOrEmpty(jhengHei)) s_cjkFallback = "Microsoft JhengHei";
                else if (!string.IsNullOrEmpty(simSun)) s_cjkFallback = "SimSun";
                else if (!string.IsNullOrEmpty(simHei)) s_cjkFallback = "SimHei";
                else if (!string.IsNullOrEmpty(dengXian)) s_cjkFallback = "DengXian";
                if (!string.IsNullOrEmpty(sans))
                    foreach (string name in new[] { "PingFang SC", "Heiti SC", "STHeiti", "Hiragino Sans GB",
                        "Source Han Sans SC", "Source Han Serif SC", "Noto Sans CJK SC", "Noto Sans SC", "WenQuanYi Micro Hei" })
                        AddCjkAlias(aliases, installed, name, sans);
                if (!string.IsNullOrEmpty(jhengHei))
                    foreach (string name in new[] { "PingFang TC", "Heiti TC", "Noto Sans CJK TC" })
                        AddCjkAlias(aliases, installed, name, jhengHei);
                if (!string.IsNullOrEmpty(simSun))
                    AddCjkAlias(aliases, installed, "Songti SC", simSun);
                if (!string.IsNullOrEmpty(kaiTi))
                    AddCjkAlias(aliases, installed, "Kaiti SC", kaiTi);
                // Latin fallback aliases for families missing on Windows. Do not add a group when
                // the name is already installed: SVG.NET FindFont scans every name in a group and
                // returns the first installed one, so an alias whose target is also installed
                // would hijack requests for that target (e.g. Times New Roman -> Georgia).
                string latinSans = arial ?? segoe ?? yaHei ?? sans;
                if (!string.IsNullOrEmpty(latinSans))
                    foreach (string name in new[] { "Helvetica", "Helvetica Neue", "HelveticaNeue",
                        "Liberation Sans", "Nimbus Sans", "Nimbus Sans L", "Lucida Grande" })
                        if (!installed.Contains(name)) AddAlias(aliases, name, latinSans);
                string serif = timesNewRoman ?? simSun;
                if (!string.IsNullOrEmpty(serif))
                    foreach (string name in new[] { "Georgia", "Garamond", "Book Antiqua",
                        "Palatino Linotype", "Liberation Serif" })
                        if (!installed.Contains(name)) AddAlias(aliases, name, serif);
                if (!string.IsNullOrEmpty(courierNew))
                    foreach (string name in new[] { "Liberation Mono", "Lucida Console" })
                        if (!installed.Contains(name)) AddAlias(aliases, name, courierNew);
            }
        }

        static void AddAlias(List<string[]> aliases, string alias, string native)
        {
            if (string.IsNullOrEmpty(alias) || string.IsNullOrEmpty(native)) return;
            if (alias.Equals(native, StringComparison.OrdinalIgnoreCase)) return;
            foreach (var group in aliases)
                if (group.Length > 0 && group[0].Equals(alias, StringComparison.OrdinalIgnoreCase)) return;
            aliases.Add(new[] { alias, native });
        }

        static void AddCjkAlias(List<string[]> aliases, HashSet<string> installed, string alias, string native)
        {
            if (!string.IsNullOrEmpty(alias)) s_cjkFamilies.Add(alias);
            if (!string.IsNullOrEmpty(native)) s_cjkFamilies.Add(native);
            if (string.IsNullOrEmpty(alias) || installed.Contains(alias)) return;
            AddAlias(aliases, alias, native);
        }

        static bool ContainsCjk(string text)
        {
            if (string.IsNullOrEmpty(text)) return false;
            foreach (char c in text)
            {
                if ((c >= 0x2E80 && c <= 0x9FFF) || (c >= 0xF900 && c <= 0xFAFF) ||
                    (c >= 0xFF00 && c <= 0xFFEF) || (c >= 0xAC00 && c <= 0xD7AF))
                    return true;
            }
            return false;
        }

        static string SelectCjkFamily(string familyList)
        {
            if (string.IsNullOrEmpty(familyList)) return s_cjkFallback;
            foreach (string part in familyList.Split(','))
            {
                string name = part.Trim().Trim('"', '\'', ' ');
                if (s_cjkFamilies.Contains(name)) return name;
            }
            return s_cjkFallback;
        }

        static void NormalizeCjkFontFamilies(XDocument xdoc)
        {
            if (string.IsNullOrEmpty(s_cjkFallback)) return;
            foreach (var e in xdoc.Descendants())
            {
                string local = e.Name.LocalName;
                if (local != "text" && local != "tspan") continue;
                if (!ContainsCjk(e.Value)) continue;
                var famAttr = e.Attribute("font-family");
                var styleAttr = e.Attribute("style");
                string familyList = famAttr != null ? famAttr.Value : null;
                if (string.IsNullOrEmpty(familyList) && styleAttr != null)
                {
                    var m = Regex.Match(styleAttr.Value, @"font-family\s*:\s*([^;]+)", RegexOptions.IgnoreCase);
                    if (m.Success) familyList = m.Groups[1].Value;
                }
                // Pick the first CJK-capable family in the list (including macOS/Linux aliases
                // above) so a preceding Latin-only family (Helvetica/Arial) cannot force GDI
                // glyph fallback to SimSun and drop bold; otherwise use the CJK fallback.
                // Nested tspans without their own font-family inherit the normalized text.
                if (local == "tspan" && string.IsNullOrEmpty(familyList)) continue;
                string chosen = SelectCjkFamily(familyList);
                if (string.IsNullOrEmpty(chosen)) continue;
                if (famAttr != null)
                {
                    famAttr.Value = chosen;
                }
                else if (styleAttr != null && Regex.IsMatch(styleAttr.Value, @"font-family\s*:", RegexOptions.IgnoreCase))
                {
                    styleAttr.Value = Regex.Replace(styleAttr.Value, @"(font-family\s*:\s*)[^;]+",
                        "${1}" + chosen, RegexOptions.IgnoreCase);
                }
                else
                {
                    e.SetAttributeValue("font-family", chosen);
                }
            }
        }

        sealed class HtmlTextRun
        {
            public string Text;
            public bool Bold;
            public HtmlTextRun(string text, bool bold) { Text = text; Bold = bold; }
        }

        static bool? ParseFontWeightValue(string value)
        {
            if (string.IsNullOrWhiteSpace(value)) return null;
            string v = value.Trim().ToLowerInvariant();
            int bang = v.IndexOf('!');
            if (bang >= 0) v = v.Substring(0, bang).Trim();
            if (v == "bold" || v == "bolder") return true;
            if (v == "normal" || v == "lighter") return false;
            if (v == "inherit" || v == "initial" || v == "unset") return null;
            int num;
            if (int.TryParse(v, out num)) return num >= 600;
            return null;
        }

        static void CollectHtmlTextRuns(XElement el, bool parentBold, List<HtmlTextRun> runs)
        {
            string tag = el.Name.LocalName.ToLowerInvariant();
            if (tag == "script" || tag == "style") return;
            bool bold = parentBold;
            if (tag == "b" || tag == "strong") bold = true;
            bool? explicitWeight = null;
            string style = (string)el.Attribute("style");
            if (!string.IsNullOrEmpty(style))
            {
                var m = Regex.Match(style, @"(?:^|;)\s*font-weight\s*:\s*([^;]+)", RegexOptions.IgnoreCase);
                if (m.Success) explicitWeight = ParseFontWeightValue(m.Groups[1].Value);
            }
            if (!explicitWeight.HasValue)
            {
                var attr = el.Attribute("font-weight");
                if (attr != null) explicitWeight = ParseFontWeightValue(attr.Value);
            }
            if (explicitWeight.HasValue) bold = explicitWeight.Value;
            foreach (var node in el.Nodes())
            {
                var txt = node as XText;
                if (txt != null)
                {
                    if (txt.Value.Length > 0) runs.Add(new HtmlTextRun(txt.Value, bold));
                    continue;
                }
                var child = node as XElement;
                if (child == null) continue;
                if (child.Name.LocalName.Equals("br", StringComparison.OrdinalIgnoreCase))
                {
                    runs.Add(new HtmlTextRun("\n", bold));
                    continue;
                }
                CollectHtmlTextRuns(child, bold, runs);
            }
        }

        // draw.io HTML labels export rich-text formatting (e.g. <b>, <strong>, inline
        // font-weight) inside <foreignObject>, while the sibling <text> fallback used by
        // SVG.NET is plain text. Promote bold runs from the HTML before foreignObject is
        // dropped so rich-text bold survives in vector previews.
        static void PromoteHtmlTextFormatting(XDocument xdoc)
        {
            foreach (var fo in xdoc.Descendants().Where(e => e.Name.LocalName == "foreignObject").ToList())
            {
                XElement text = fo.ElementsAfterSelf().FirstOrDefault(e => e.Name.LocalName == "text");
                if (text == null && fo.Parent != null)
                    text = fo.Parent.Elements().FirstOrDefault(e => e.Name.LocalName == "text");
                if (text == null || text.HasElements) continue;
                var rawRuns = new List<HtmlTextRun>();
                CollectHtmlTextRuns(fo, false, rawRuns);
                var runs = new List<HtmlTextRun>();
                foreach (var run in rawRuns)
                {
                    if (run.Text.Length == 0) continue;
                    if (runs.Count > 0 && runs[runs.Count - 1].Bold == run.Bold)
                        runs[runs.Count - 1].Text += run.Text;
                    else
                        runs.Add(new HtmlTextRun(run.Text, run.Bold));
                }
                if (runs.Count == 0 || !runs.Any(r => r.Bold)) continue;
                string full = string.Concat(runs.Select(r => r.Text));
                if (!string.Equals(text.Value, full, StringComparison.Ordinal)) continue;
                if (runs.All(r => r.Bold))
                {
                    text.SetAttributeValue("font-weight", "bold");
                    continue;
                }
                text.SetAttributeValue("font-weight", "normal");
                text.SetAttributeValue(XNamespace.Xml + "space", "preserve");
                text.RemoveNodes();
                foreach (var run in runs)
                {
                    if (run.Bold)
                    {
                        var tspan = new XElement(text.Name.Namespace + "tspan",
                            new XAttribute("font-weight", "bold"), run.Text);
                        text.Add(tspan);
                    }
                    else
                    {
                        text.Add(new XText(run.Text));
                    }
                }
            }
        }

        public PreviewResult Convert(string svg, byte[] pngFallback, Native.SIZE extentHimetric)
        {
            RegisterLocalizedFonts();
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

        // draw.io 33.x emits light-dark(<light>, <dark>) and var(--ge-adaptive-fg, <fallback>)
        // inline CSS for adaptive light/dark themes. Svg.NET / ExCSS cannot parse those CSS
        // values and falls back to black for fill, turning white/light shapes solid black in the
        // EMF preview. Office previews are always light-mode, so resolve to the light argument.
        public static string NormalizeAdaptiveColors(string svg)
        {
            if (string.IsNullOrEmpty(svg) ||
                (svg.IndexOf("light-dark(", StringComparison.OrdinalIgnoreCase) < 0 &&
                 svg.IndexOf("var(--", StringComparison.OrdinalIgnoreCase) < 0 &&
                 svg.IndexOf("--ge-adaptive-fg", StringComparison.OrdinalIgnoreCase) < 0))
                return svg;
            var sb = new StringBuilder(svg.Length);
            for (int i = 0; i < svg.Length; )
            {
                int idx = svg.IndexOf("light-dark(", i, StringComparison.OrdinalIgnoreCase);
                if (idx < 0) { sb.Append(svg, i, svg.Length - i); break; }
                sb.Append(svg, i, idx - i);
                int start = idx + "light-dark(".Length, p = start, depth = 1, comma = -1;
                while (p < svg.Length && depth > 0)
                {
                    if (svg[p] == '(') depth++;
                    else if (svg[p] == ')') depth--;
                    else if (svg[p] == ',' && depth == 1 && comma < 0) comma = p;
                    p++;
                }
                sb.Append(comma > start && depth == 0
                    ? svg.Substring(start, comma - start)
                    : "#000000");
                i = p;
            }
            string result = sb.ToString();
            result = Regex.Replace(result, @"var\(\s*--[\w-]+\s*,\s*([^)]+)\)", "$1",
                RegexOptions.IgnoreCase);
            result = Regex.Replace(result, @"<style\b[^>]*>(?:(?!</style>).)*?</style>",
                m => (m.Value.IndexOf("light-dark", StringComparison.OrdinalIgnoreCase) >= 0 ||
                      m.Value.IndexOf("--ge-adaptive-fg", StringComparison.OrdinalIgnoreCase) >= 0)
                     ? "" : m.Value,
                RegexOptions.Singleline | RegexOptions.IgnoreCase);
            return result;
        }

        public static SvgDocument PreprocessSvg(string svg, out int width, out int height)
        {
            RegisterLocalizedFonts();
            width = 0; height = 0;
            XDocument xdoc = XDocument.Parse(NormalizeAdaptiveColors(svg));
            PromoteHtmlTextFormatting(xdoc);
            foreach (var node in xdoc.Descendants().Where(e => e.Name.LocalName == "foreignObject").ToList())
                node.Remove();
            foreach (var sw in xdoc.Descendants().Where(e => e.Name.LocalName == "switch" && e.Value.Contains("Text is not SVG")).ToList())
                sw.Remove();
            NormalizeCjkFontFamilies(xdoc);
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
                    Native.SetMapMode(hdcMeta, Native.MM_ANISOTROPIC);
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
                    if (hmf == IntPtr.Zero) throw new InvalidOperationException("CloseMetaFile failed");
                    try
                    {
                        uint size = GetMetaFileBitsEx(hmf, 0, null);
                        if (!ok || size <= 18)
                            throw new InvalidOperationException("EMF->WMF replay failed (enum=" + ok + ", size=" + size + ")");
                        byte[] result = new byte[size];
                        GetMetaFileBitsEx(hmf, size, result);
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
