using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using DrawioOleServer;

static class VisualTests
{
    sealed class VisualCase
    {
        public string Id, Name, File, Description;
        public double PixelTolerance = 32;
        public double MaxDiffRatio = 0.15;
        public double MinSsim = 0.70;
    }

    sealed class Metrics
    {
        public int Width, Height, ChangedPixels;
        public double DiffRatio, Ssim, MeanAbsDiff;
        public int BBoxLeft = -1, BBoxTop = -1, BBoxRight = -1, BBoxBottom = -1;
    }

    static readonly VisualCase[] Cases = new[]
    {
        new VisualCase { Id = "sample", Name = "真实复杂图", File = "sample.drawio",
            Description = "现有火车控制系统全图，综合图形、中文粗体与布局",
            MaxDiffRatio = 0.0325, MinSsim = 0.889 },
        new VisualCase { Id = "shapes-basic", Name = "基础形状", File = "visual/shapes-basic.drawio",
            Description = "矩形/圆角矩形/椭圆/菱形/六边形/三角形、填充与描边",
            MaxDiffRatio = 0.0358, MinSsim = 0.894 },
        new VisualCase { Id = "edges-arrows", Name = "连线与箭头", File = "visual/edges-arrows.drawio",
            Description = "直线/折线连接、起止箭头、箭头样式与线宽",
            MaxDiffRatio = 0.0271, MinSsim = 0.920 },
        new VisualCase { Id = "edges-dashed-curves", Name = "虚线曲线", File = "visual/edges-dashed-curves.drawio",
            Description = "虚线/点线、曲线连接、折点与拐点",
            MaxDiffRatio = 0.0281, MinSsim = 0.921 },
        new VisualCase { Id = "paths-curves", Name = "路径曲线", File = "visual/paths-curves.drawio",
            Description = "文档/圆柱/标注/云/胶带等含曲线轮廓的 draw.io 形状",
            MaxDiffRatio = 0.0420, MinSsim = 0.878 },
        new VisualCase { Id = "transforms-rotation", Name = "变换旋转", File = "visual/transforms-rotation.drawio",
            Description = "旋转、翻转与透明度叠加的变换",
            MaxDiffRatio = 0.0471, MinSsim = 0.857 },
        new VisualCase { Id = "shapes-overlap", Name = "叠放层级", File = "visual/shapes-overlap.drawio",
            Description = "重叠形状、z-order 与叠放文字",
            MaxDiffRatio = 0.0294, MinSsim = 0.919 },
        new VisualCase { Id = "colors-basic", Name = "基础颜色", File = "visual/colors-basic.drawio",
            Description = "深色/浅色填充、黑白描边、文字颜色与圆角",
            MaxDiffRatio = 0.0349, MinSsim = 0.874 },
        new VisualCase { Id = "colors-adaptive", Name = "自适应颜色", File = "visual/colors-adaptive.drawio",
            Description = "draw.io 33 light-dark()/var(--ge-adaptive-fg) 浅色主题解析",
            MaxDiffRatio = 0.0466, MinSsim = 0.860 },
        new VisualCase { Id = "opacity-transparency", Name = "透明度", File = "visual/opacity-transparency.drawio",
            Description = "整体透明度、fillOpacity、strokeOpacity 与半透明叠加",
            MaxDiffRatio = 0.0497, MinSsim = 0.719 },
        new VisualCase { Id = "gradients", Name = "渐变", File = "visual/gradients.drawio",
            Description = "线性/径向/方向渐变填充与描边",
            MaxDiffRatio = 0.0286, MinSsim = 0.910 },
        new VisualCase { Id = "stroke-styles", Name = "线型线帽", File = "visual/stroke-styles.drawio",
            Description = "多种虚线模式、粗线宽、圆角与虚线形状描边",
            MaxDiffRatio = 0.0346, MinSsim = 0.885 },
        new VisualCase { Id = "text-latin", Name = "拉丁字体", File = "visual/text-latin.drawio",
            Description = "Helvetica/Arial/Times New Roman/Courier New/Verdana/Tahoma 字体映射",
            MaxDiffRatio = 0.0598, MinSsim = 0.838 },
        new VisualCase { Id = "text-cjk-fonts", Name = "中文字体", File = "visual/text-cjk-fonts.drawio",
            Description = "微软雅黑/宋体/黑体/楷体/仿宋/等线本地化字体映射",
            MaxDiffRatio = 0.0674, MinSsim = 0.824 },
        new VisualCase { Id = "text-cjk-extended", Name = "常见中文字体扩展", File = "visual/text-cjk-extended.drawio",
            Description = "微软雅黑 Light/UI、微软正黑体、新宋体、等线 Light、幼圆、隶书、华文字体、方正姚体/舒体",
            MaxDiffRatio = 0.0799, MinSsim = 0.790 },
        new VisualCase { Id = "text-multiline-align", Name = "多行对齐", File = "visual/text-multiline-align.drawio",
            Description = "自动换行、多行文本、左右对齐与垂直对齐",
            MaxDiffRatio = 0.0940, MinSsim = 0.738 },
        new VisualCase { Id = "text-bold-whole", Name = "整格加粗", File = "visual/text-bold-whole.drawio",
            Description = "整格 fontStyle=1 的中英文粗体与常规并排对比",
            MaxDiffRatio = 0.0587, MinSsim = 0.852 },
        new VisualCase { Id = "text-bold-rich", Name = "富文本加粗", File = "visual/text-bold-rich.drawio",
            Description = "HTML b/strong/span font-weight 整段与局部加粗",
            MaxDiffRatio = 0.0880, MinSsim = 0.781 },
        new VisualCase { Id = "text-size-small-large", Name = "字号跨度", File = "visual/text-size-small-large.drawio",
            Description = "9~12px 小字号与 24~40px 大字号",
            MaxDiffRatio = 0.0866, MinSsim = 0.801 },
        new VisualCase { Id = "images-datauri", Name = "嵌入图片", File = "visual/images-datauri.drawio",
            Description = "data URI PNG/SVG 图片、缩放与固定尺寸嵌入",
            MaxDiffRatio = 0.0570, MinSsim = 0.896 }
    };

    static readonly double[] GaussianKernel = MakeGaussianKernel();

    public static int Run()
    {
        PreviewSelfCheck.VerifyDependencies();
        string baseDir = AppDomain.CurrentDomain.BaseDirectory;
        string fixturesDir = Path.Combine(baseDir, "fixtures");
        string reportRoot = Path.Combine(baseDir, "visual-report");
        if (Directory.Exists(reportRoot)) Directory.Delete(reportRoot, true);
        Directory.CreateDirectory(reportRoot);

        RunSelfTests();

        int failed = 0;
        var summary = new StringBuilder();
        summary.AppendLine("SVG vs EMF visual report");
        foreach (var c in Cases)
        {
            string line;
            bool ok = RunCase(c, fixturesDir, reportRoot, out line);
            if (!ok) failed++;
            Console.WriteLine("  " + (ok ? "OK " : "FAIL ") + line);
            summary.AppendLine(line);
        }
        summary.AppendLine(failed == 0 ? "RESULT: PASS" : "RESULT: FAIL (" + failed + " case(s))");
        string summaryPath = Path.Combine(reportRoot, "summary.txt");
        File.WriteAllText(summaryPath, summary.ToString(), new UTF8Encoding(false));
        Console.WriteLine("  Report: " + summaryPath);
        return failed;
    }

    static void RunSelfTests()
    {
        using (var a = MakeTestBitmap(64, 64, Color.White))
        {
            FillRect(a, 10, 10, 24, 24, Color.FromArgb(0x33, 0x33, 0x33));
            using (var b = MakeTestBitmap(64, 64, Color.White))
            {
                FillRect(b, 10, 10, 24, 24, Color.FromArgb(0x33, 0x33, 0x33));
                Bitmap diff;
                Metrics m = CompareBitmaps(a, b, 32, out diff);
                diff.Dispose();
                RunTests.Assert(m.ChangedPixels == 0 && m.DiffRatio == 0 && m.Ssim > 0.999,
                    "Identical images compare equal (diff=" + m.DiffRatio + ", ssim=" + m.Ssim + ")");
            }
            using (var c = MakeTestBitmap(64, 64, Color.White))
            {
                FillRect(c, 30, 10, 24, 24, Color.FromArgb(0x33, 0x33, 0x33));
                Bitmap diff;
                Metrics m = CompareBitmaps(a, c, 32, out diff);
                diff.Dispose();
                RunTests.Assert(m.ChangedPixels > 0 && m.DiffRatio > 0.01,
                    "Shifted shape is detected (diff=" + m.DiffRatio + ")");
            }
            using (var d = MakeTestBitmap(64, 64, Color.White))
            {
                FillRect(d, 10, 10, 24, 24, Color.FromArgb(0x47, 0x33, 0x33));
                Bitmap diff;
                Metrics m = CompareBitmaps(a, d, 32, out diff);
                diff.Dispose();
                RunTests.Assert(m.ChangedPixels == 0, "Differences within PixelTolerance are ignored");
            }
            using (var black = MakeTestBitmap(64, 64, Color.Black))
            {
                Bitmap diff;
                Metrics m = CompareBitmaps(a, black, 32, out diff);
                diff.Dispose();
                RunTests.Assert(m.Ssim < 0.5, "Large structural/color change lowers SSIM (ssim=" + m.Ssim + ")");
            }
            using (var small = MakeTestBitmap(32, 32, Color.White))
            {
                bool threw = false;
                try
                {
                    Bitmap diff;
                    CompareBitmaps(a, small, 32, out diff).ToString();
                    diff.Dispose();
                }
                catch (Exception ex) { threw = ex.Message.IndexOf("size mismatch", StringComparison.OrdinalIgnoreCase) >= 0; }
                RunTests.Assert(threw, "Image size mismatch must throw");
            }
        }
        byte[] transparentPng;
        using (var tb = new Bitmap(8, 8, PixelFormat.Format32bppArgb))
        using (var ms = new MemoryStream())
        {
            tb.Save(ms, ImageFormat.Png);
            transparentPng = ms.ToArray();
        }
        using (var rb = LoadReference(transparentPng))
        {
            Color p = rb.GetPixel(0, 0);
            RunTests.Assert(p.A == 255 && p.R == 255 && p.G == 255 && p.B == 255,
                "Transparent reference PNG composites onto white");
        }
        string xmlA = "<mxfile host=\"test\"><diagram id=\"a\" name=\"a\"><mxGraphModel><root>" +
            "<mxCell id=\"0\"/><mxCell id=\"1\" parent=\"0\"/>" +
            "<mxCell id=\"2\" value=\"A\" style=\"rounded=1;html=1;\" vertex=\"1\" parent=\"1\">" +
            "<mxGeometry x=\"0\" y=\"0\" width=\"80\" height=\"40\" as=\"geometry\"/></mxCell>" +
            "</root></mxGraphModel></diagram></mxfile>";
        string xmlB = "<mxfile host=\"test\"><diagram id=\"b\" name=\"b\"><mxGraphModel><root>" +
            "<mxCell id=\"0\"/><mxCell id=\"1\" parent=\"0\"/>" +
            "<mxCell id=\"2\" value=\"B\" style=\"rounded=1;html=1;\" vertex=\"1\" parent=\"1\">" +
            "<mxGeometry x=\"0\" y=\"0\" width=\"160\" height=\"80\" as=\"geometry\"/></mxCell>" +
            "</root></mxGraphModel></diagram></mxfile>";
        string svgA, svgB; byte[] pngA, pngB;
        RunTests.Assert(PreviewRenderer.RenderSvgAndPng(xmlA, 30000, out svgA, out pngA), "Sequential export A failed");
        RunTests.Assert(PreviewRenderer.RenderSvgAndPng(xmlB, 30000, out svgB, out pngB), "Sequential export B failed");
        RunTests.Assert(!string.Equals(svgA, svgB, StringComparison.Ordinal), "Sequential export returned stale SVG");
        int seqAw, seqAh, seqBw, seqBh;
        using (var ms = new MemoryStream(pngA)) using (var img = Image.FromStream(ms)) { seqAw = img.Width; seqAh = img.Height; }
        using (var ms = new MemoryStream(pngB)) using (var img = Image.FromStream(ms)) { seqBw = img.Width; seqBh = img.Height; }
        RunTests.Assert(seqBw > seqAw && seqBh > seqAh,
            "Sequential export returned stale PNG size " + seqAw + "x" + seqAh + " -> " + seqBw + "x" + seqBh);
        string tmpRoot = Path.Combine(Path.GetTempPath(), "drawio-ole-visual-selftest-" + System.Diagnostics.Process.GetCurrentProcess().Id);
        string tmpReport = Path.Combine(tmpRoot, "report");
        Directory.CreateDirectory(tmpRoot);
        try
        {
            string line;
            var missing = new VisualCase { Id = "missing", Name = "Missing fixture", File = "does-not-exist.drawio", Description = "selftest" };
            bool ok = RunCase(missing, tmpRoot, tmpReport, out line);
            RunTests.Assert(!ok && File.Exists(Path.Combine(tmpReport, "missing", "metrics.txt")),
                "Missing fixture fails without throwing");
            RunTests.Assert(line.Contains("Fixture not found"), "Missing fixture error recorded: " + line);

            File.WriteAllText(Path.Combine(tmpRoot, "empty.drawio"), "  \r\n", new UTF8Encoding(false));
            var empty = new VisualCase { Id = "empty", Name = "Empty fixture", File = "empty.drawio", Description = "selftest" };
            bool emptyOk = RunCase(empty, tmpRoot, tmpReport, out line);
            RunTests.Assert(!emptyOk && File.Exists(Path.Combine(tmpReport, "empty", "metrics.txt")),
                "Empty fixture fails without throwing");
            RunTests.Assert(line.Contains("Fixture is empty"), "Empty fixture error recorded: " + line);
        }
        finally { try { Directory.Delete(tmpRoot, true); } catch { } }
        Console.WriteLine("  OK comparison self-tests");
    }

    static bool RunCase(VisualCase c, string fixturesDir, string reportRoot, out string summary)
    {
        string caseDir = Path.Combine(reportRoot, c.Id);
        Directory.CreateDirectory(caseDir);
        var metrics = new StringBuilder();
        bool ok = false;
        string error = null;
        Metrics m = null;
        int w = 0, h = 0, svgChars = 0, pngBytes = 0, emfBytes = 0;
        try
        {
            string fixturePath = Path.Combine(fixturesDir, c.File.Replace('/', Path.DirectorySeparatorChar));
            if (!File.Exists(fixturePath)) throw new FileNotFoundException("Fixture not found", fixturePath);
            string xml = File.ReadAllText(fixturePath, Encoding.UTF8);
            if (string.IsNullOrWhiteSpace(xml)) throw new Exception("Fixture is empty");
            string svg; byte[] png;
            if (!PreviewRenderer.RenderSvgAndPng(xml, 30000, out svg, out png))
                throw new Exception("draw.io SVG/PNG export failed");
            if (string.IsNullOrEmpty(svg) || svg.IndexOf("<svg", StringComparison.Ordinal) < 0)
                throw new Exception("Exported SVG is empty or invalid");
            svgChars = svg.Length;
            pngBytes = png.Length;
            var result = new SvgNetPreviewConverter().Convert(svg, png, new Native.SIZE { cx = 40000, cy = 40000 });
            if (result == null || !result.IsVector || result.Emf == null || result.Emf.Length == 0)
                throw new Exception("SVG conversion produced PNG fallback or empty EMF");
            emfBytes = result.Emf.Length;
            using (var refBmp = LoadReference(png))
            using (var emfBmp = RenderEmf(result.Emf, refBmp.Width, refBmp.Height))
            {
                w = refBmp.Width;
                h = refBmp.Height;
                refBmp.Save(Path.Combine(caseDir, "reference.png"), ImageFormat.Png);
                emfBmp.Save(Path.Combine(caseDir, "emf.png"), ImageFormat.Png);
                Bitmap diffBmp;
                m = CompareBitmaps(refBmp, emfBmp, c.PixelTolerance, out diffBmp);
                try
                {
                    diffBmp.Save(Path.Combine(caseDir, "diff.png"), ImageFormat.Png);
                    using (var compare = CombineBitmaps(refBmp, emfBmp, diffBmp))
                        compare.Save(Path.Combine(caseDir, "compare.png"), ImageFormat.Png);
                }
                finally { diffBmp.Dispose(); }
                ok = m.DiffRatio <= c.MaxDiffRatio && m.Ssim >= c.MinSsim;
            }
        }
        catch (Exception ex)
        {
            ok = false;
            error = ex.Message;
        }
        metrics.AppendLine("case: " + c.Id + " (" + c.Name + ")");
        metrics.AppendLine("description: " + c.Description);
        metrics.AppendLine("fixture: " + c.File);
        metrics.AppendLine("result: " + (ok ? "PASS" : "FAIL"));
        if (w > 0) metrics.AppendLine("dimensions: " + w + "x" + h);
        if (svgChars > 0) metrics.AppendLine("svgChars: " + svgChars);
        if (pngBytes > 0) metrics.AppendLine("pngBytes: " + pngBytes);
        if (emfBytes > 0) metrics.AppendLine("emfBytes: " + emfBytes);
        if (m != null)
        {
            metrics.AppendLine(string.Format(CultureInfo.InvariantCulture, "diffRatio: {0:F6} (max {1:F6})", m.DiffRatio, c.MaxDiffRatio));
            metrics.AppendLine(string.Format(CultureInfo.InvariantCulture, "ssim: {0:F6} (min {1:F6})", m.Ssim, c.MinSsim));
            metrics.AppendLine(string.Format(CultureInfo.InvariantCulture, "meanAbsDiff: {0:F4}", m.MeanAbsDiff));
            metrics.AppendLine("changedPixels: " + m.ChangedPixels);
            metrics.AppendLine("diffBBox: " + (m.BBoxLeft >= 0
                ? (m.BBoxLeft + "," + m.BBoxTop + ".." + m.BBoxRight + "," + m.BBoxBottom) : "none"));
            metrics.AppendLine(string.Format(CultureInfo.InvariantCulture, "pixelTolerance: {0:F0}", c.PixelTolerance));
        }
        if (!string.IsNullOrEmpty(error)) metrics.AppendLine("error: " + error);
        File.WriteAllText(Path.Combine(caseDir, "metrics.txt"), metrics.ToString(), new UTF8Encoding(false));
        if (m != null)
            summary = string.Format(CultureInfo.InvariantCulture, "{0} | {1} | diff={2:F6}/{3:F6} | ssim={4:F4}/{5:F4}{6}",
                ok ? "PASS" : "FAIL", c.Id, m.DiffRatio, c.MaxDiffRatio, m.Ssim, c.MinSsim,
                string.IsNullOrEmpty(error) ? "" : " | " + error);
        else
            summary = "FAIL | " + c.Id + " | " + (error ?? "unknown error");
        return ok;
    }

    static Bitmap LoadReference(byte[] png)
    {
        using (var ms = new MemoryStream(png))
        using (var img = Image.FromStream(ms))
        {
            var bmp = new Bitmap(img.Width, img.Height, PixelFormat.Format32bppArgb);
            using (var g = Graphics.FromImage(bmp))
            {
                g.Clear(Color.White);
                g.DrawImage(img, new Rectangle(0, 0, img.Width, img.Height));
            }
            return bmp;
        }
    }

    static Bitmap RenderEmf(byte[] emf, int w, int h)
    {
        IntPtr hemf = Native.SetEnhMetaFileBits((uint)emf.Length, emf);
        if (hemf == IntPtr.Zero) throw new Exception("SetEnhMetaFileBits failed");
        try
        {
            var bmp = new Bitmap(w, h, PixelFormat.Format32bppArgb);
            try
            {
                using (var g = Graphics.FromImage(bmp))
                {
                    g.Clear(Color.White);
                    var rc = new Native.RECT { left = 0, top = 0, right = w, bottom = h };
                    bool played = Native.PlayEnhMetaFile(g.GetHdc(), hemf, ref rc);
                    g.ReleaseHdc();
                    if (!played) throw new Exception("PlayEnhMetaFile failed");
                }
                return bmp;
            }
            catch { bmp.Dispose(); throw; }
        }
        finally { Native.DeleteEnhMetaFile(hemf); }
    }

    static Metrics CompareBitmaps(Bitmap refBmp, Bitmap emfBmp, double pixelTolerance, out Bitmap diffBmp)
    {
        if (refBmp.Width != emfBmp.Width || refBmp.Height != emfBmp.Height)
            throw new Exception("Image size mismatch: reference " + refBmp.Width + "x" + refBmp.Height +
                " vs EMF " + emfBmp.Width + "x" + emfBmp.Height);
        int w = refBmp.Width, h = refBmp.Height, n = w * h;
        int[] a = ReadPixels(refBmp);
        int[] b = ReadPixels(emfBmp);
        double[] lumA = new double[n];
        double[] lumB = new double[n];
        int[] diffPixels = new int[n];
        int changedCount = 0, minX = w, minY = h, maxX = -1, maxY = -1;
        double absSum = 0;
        for (int y = 0; y < h; y++)
        {
            for (int x = 0; x < w; x++)
            {
                int i = y * w + x;
                int pa = a[i], pb = b[i];
                int r1 = (pa >> 16) & 0xFF, g1 = (pa >> 8) & 0xFF, b1 = pa & 0xFF;
                int r2 = (pb >> 16) & 0xFF, g2 = (pb >> 8) & 0xFF, b2 = pb & 0xFF;
                double dr = Math.Abs(r1 - r2), dg = Math.Abs(g1 - g2), db = Math.Abs(b1 - b2);
                absSum += dr + dg + db;
                lumA[i] = 0.299 * r1 + 0.587 * g1 + 0.114 * b1;
                lumB[i] = 0.299 * r2 + 0.587 * g2 + 0.114 * b2;
                bool isChanged = Math.Max(dr, Math.Max(dg, db)) > pixelTolerance;
                if (isChanged)
                {
                    changedCount++;
                    if (x < minX) minX = x;
                    if (x > maxX) maxX = x;
                    if (y < minY) minY = y;
                    if (y > maxY) maxY = y;
                }
                if (isChanged)
                    diffPixels[i] = unchecked((int)0xFFFF0000);
                else
                {
                    int fade = 255 - (int)((255 - (int)lumA[i]) * 0.30);
                    if (fade < 0) fade = 0;
                    if (fade > 255) fade = 255;
                    diffPixels[i] = unchecked((int)(0xFF000000 | ((uint)fade << 16) | ((uint)fade << 8) | (uint)fade));
                }
            }
        }
        diffBmp = CreateBitmapFromPixels(diffPixels, w, h);
        return new Metrics
        {
            Width = w,
            Height = h,
            ChangedPixels = changedCount,
            DiffRatio = n == 0 ? 0 : (double)changedCount / n,
            MeanAbsDiff = n == 0 ? 0 : absSum / (n * 3.0),
            Ssim = ComputeSsim(lumA, lumB, w, h),
            BBoxLeft = maxX >= 0 ? minX : -1,
            BBoxTop = maxX >= 0 ? minY : -1,
            BBoxRight = maxX >= 0 ? maxX : -1,
            BBoxBottom = maxX >= 0 ? maxY : -1
        };
    }

    static double[] MakeGaussianKernel()
    {
        const int radius = 5;
        const double sigma = 1.5;
        double[] k = new double[radius * 2 + 1];
        double sum = 0;
        for (int i = -radius; i <= radius; i++)
        {
            double v = Math.Exp(-(i * i) / (2 * sigma * sigma));
            k[i + radius] = v;
            sum += v;
        }
        for (int i = 0; i < k.Length; i++) k[i] /= sum;
        return k;
    }

    static double[] BlurPass(double[] src, int w, int h, bool horizontal)
    {
        double[] dst = new double[w * h];
        int radius = GaussianKernel.Length / 2;
        for (int y = 0; y < h; y++)
        {
            for (int x = 0; x < w; x++)
            {
                double acc = 0, wsum = 0;
                if (horizontal)
                {
                    for (int k = -radius; k <= radius; k++)
                    {
                        int xx = x + k;
                        if (xx < 0 || xx >= w) continue;
                        double wt = GaussianKernel[k + radius];
                        acc += src[y * w + xx] * wt;
                        wsum += wt;
                    }
                }
                else
                {
                    for (int k = -radius; k <= radius; k++)
                    {
                        int yy = y + k;
                        if (yy < 0 || yy >= h) continue;
                        double wt = GaussianKernel[k + radius];
                        acc += src[yy * w + x] * wt;
                        wsum += wt;
                    }
                }
                dst[y * w + x] = wsum > 0 ? acc / wsum : 0;
            }
        }
        return dst;
    }

    static double[] GaussianBlur(double[] src, int w, int h)
    {
        return BlurPass(BlurPass(src, w, h, true), w, h, false);
    }

    static double ComputeSsim(double[] a, double[] b, int w, int h)
    {
        int n = w * h;
        double[] a2 = new double[n], b2 = new double[n], ab = new double[n];
        for (int i = 0; i < n; i++)
        {
            a2[i] = a[i] * a[i];
            b2[i] = b[i] * b[i];
            ab[i] = a[i] * b[i];
        }
        double[] muA = GaussianBlur(a, w, h);
        double[] muB = GaussianBlur(b, w, h);
        double[] muA2 = GaussianBlur(a2, w, h);
        double[] muB2 = GaussianBlur(b2, w, h);
        double[] muAB = GaussianBlur(ab, w, h);
        const double C1 = 6.5025;   // (0.01 * 255)^2
        const double C2 = 58.5225;  // (0.03 * 255)^2
        double sum = 0;
        for (int i = 0; i < n; i++)
        {
            double ma = muA[i], mb = muB[i];
            double va = Math.Max(0, muA2[i] - ma * ma);
            double vb = Math.Max(0, muB2[i] - mb * mb);
            double cov = muAB[i] - ma * mb;
            double s = ((2 * ma * mb + C1) * (2 * cov + C2)) /
                ((ma * ma + mb * mb + C1) * (va + vb + C2));
            sum += s;
        }
        return n == 0 ? 1 : sum / n;
    }

    static int[] ReadPixels(Bitmap bmp)
    {
        int w = bmp.Width, h = bmp.Height;
        var data = bmp.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
        try
        {
            int[] pixels = new int[w * h];
            byte[] row = new byte[w * 4];
            for (int y = 0; y < h; y++)
            {
                Marshal.Copy(IntPtr.Add(data.Scan0, y * data.Stride), row, 0, w * 4);
                Buffer.BlockCopy(row, 0, pixels, y * w * 4, w * 4);
            }
            return pixels;
        }
        finally { bmp.UnlockBits(data); }
    }

    static Bitmap CreateBitmapFromPixels(int[] pixels, int w, int h)
    {
        var bmp = new Bitmap(w, h, PixelFormat.Format32bppArgb);
        var data = bmp.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.WriteOnly, PixelFormat.Format32bppArgb);
        try
        {
            byte[] row = new byte[w * 4];
            for (int y = 0; y < h; y++)
            {
                Buffer.BlockCopy(pixels, y * w * 4, row, 0, w * 4);
                Marshal.Copy(row, 0, IntPtr.Add(data.Scan0, y * data.Stride), w * 4);
            }
        }
        finally { bmp.UnlockBits(data); }
        return bmp;
    }

    static Bitmap CombineBitmaps(Bitmap a, Bitmap b, Bitmap diff)
    {
        const int gap = 8;
        int w = a.Width * 3 + gap * 2, h = a.Height;
        var combined = new Bitmap(w, h, PixelFormat.Format32bppArgb);
        using (var g = Graphics.FromImage(combined))
        {
            g.Clear(Color.White);
            g.DrawImage(a, new Rectangle(0, 0, a.Width, a.Height));
            g.DrawImage(b, new Rectangle(a.Width + gap, 0, b.Width, b.Height));
            g.DrawImage(diff, new Rectangle((a.Width + gap) * 2, 0, diff.Width, diff.Height));
        }
        return combined;
    }

    static Bitmap MakeTestBitmap(int w, int h, Color background)
    {
        var bmp = new Bitmap(w, h, PixelFormat.Format32bppArgb);
        using (var g = Graphics.FromImage(bmp)) g.Clear(background);
        return bmp;
    }

    static void FillRect(Bitmap bmp, int x, int y, int w, int h, Color color)
    {
        using (var g = Graphics.FromImage(bmp))
        using (var br = new SolidBrush(color))
            g.FillRectangle(br, x, y, w, h);
    }
}
