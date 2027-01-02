# SVG 与 EMF 视觉一致性对比测试实施计划

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 建立 `DrawioOleServer.Tests.exe visual` 视觉回归套件，自动对比 draw.io 导出 PNG 与同一 SVG 转换出的 EMF 回放图，覆盖 19 个细粒度夹具，输出差异报告并接入 `scripts\acceptance.ps1` 门禁。

**Architecture:** 复用隐藏 WebView2/draw.io 会话，对每个 `.drawio` 夹具一次导出官方 SVG 与 PNG；SVG 经 `SvgNetPreviewConverter` 转真矢量 EMF，再用 `PlayEnhMetaFile` 按参考 PNG 尺寸回放。`VisualTests.cs` 内部实现白底归一化、像素差异率 + SSIM 双指标和报告生成，不引入新依赖。独立的 PowerShell 包装脚本与 `_test-run.ps1` watchdog 负责超时和进程树清理。

**Tech Stack:** C# / .NET Framework 4.7.2+ / Roslyn csc、System.Drawing (GDI+)、WebView2 + 随包 draw.io webapp、PowerShell 5.1。

**Spec:** `docs/superpowers/specs/2027-01-02-svg-emf-visual-tests-design.md`

## Global Constraints

- 平台 Windows x64；使用仓库现有 Roslyn `csc.exe` 与 .NET Framework 参考程序集构建，不引入新 NuGet 包或第三方图像库。
- 所有 `.ps1` 文件必须纯 ASCII、兼容 PowerShell 5.1。
- 视觉套件只通过 `visual` 入口运行；不得把 `VisualTests` 加入 `DrawioOleServer.Tests.exe all`。
- 图像比较只使用 `System.Drawing` / `System.Drawing.Imaging`；参考 PNG 必须白底合成，EMF 按参考 PNG 尺寸回放。
- 不设 `expected-diff` 豁免；测试暴露的真实视觉差异必须修复到全部用例通过。
- 提交信息使用中文 UTF-8 无 BOM 临时文件，通过 `git -c i18n.commitEncoding=UTF-8 commit -F <file>` 提交。
- 不运行完整 `scripts\acceptance.ps1`（耗时较长，除非用户明确要求）；本计划用 `scripts\test-visual.ps1`、`DrawioOleServer.Tests.exe visual` 和 `DrawioOleServer.Tests.exe all` 做定向验证。
- 每次 GUI/WebView2 测试后清理残留进程；不要全局误杀用户其他 `msedgewebview2.exe`。
- 不把 `out/visual-report/` 或临时测试输出加入版本库。

## Review Focus

1. **透明 PNG 参考图合成**：draw.io 导出的 PNG 带 alpha 通道，透明区域必须合成到纯白背景后再比较；`VisualTests.RunSelfTests` 中构造全透明 PNG 验证 `LoadReference` 得到不透明白色像素。
2. **EMF 回放尺寸与参考 PNG 不一致**：draw.io 导出 PNG 通常是 SVG 像素的 2 倍；必须把 EMF 回放到参考 PNG 的 `Width x Height`，不能使用 EMF 自身记录的 SVG 尺寸。`RunCase` 对所有用例按 `refBmp.Width/Height` 回放；`VisualTests.RunSelfTests` 增加尺寸不一致直接抛错的断言，Task 1 的 smoke 测试验证 PNG 尺寸可被读取。
3. **顺序加载夹具时导出串数据**：同一个隐藏 WebView2 会话连续导出多个夹具，第二个夹具若拿到上一个夹具的 SVG/PNG 会静默误判。Task 1 的 smoke 测试连续调用 `RenderSvgAndPng` 两次（`sample.drawio` 与一个 80x40 小图），断言两次 SVG/PNG 不同且小图尺寸明显更小。
4. **抗锯齿/字体 hinting 噪声误报**：像素差异在 `PixelTolerance` 内必须忽略；`VisualTests.RunSelfTests` 构造单通道差值 20 的图块并断言 `ChangedPixels == 0`，同时断言明显错位和全黑变化会被检出且 SSIM 显著下降。
5. **缺失夹具或导出失败导致中断**：单个用例失败必须记录错误、继续执行其余用例并在 `summary.txt` 汇总。`VisualTests.RunSelfTests` 用一个不存在的夹具路径调用 `RunCase`，断言返回失败且 `metrics.txt` 写入 `Fixture not found`，不抛异常。

---

### Task 1: 成对导出隐藏 renderer 的 SVG 与 PNG

**Files:**
- Modify: `src/DrawioOleServer/PreviewRenderer.cs`
- Create: `tests/VisualTests.cs`
- Modify: `tests/RunTests.cs`

**Interfaces:**
- Consumes: `PreviewRenderer.Ensure(int timeoutMs)`、`PreviewRenderer.s_bridge`、`EmbedBridge.RequestInitialLoad(string xml)`、`EmbedBridge.WaitForLoad(int timeoutMs)`、`EmbedBridge.ExportSvg(int timeoutMs)`、`EmbedBridge.ExportPng(int timeoutMs)`。
- Produces: `PreviewRenderer.RenderSvgAndPng(string xml, int timeoutMs, out string svg, out byte[] png)`（`internal`/`public` 同现有 `RenderSvg` 风格，返回 `bool`）；测试套件名 `visual` 依赖 `VisualTests.Run()`。

- [ ] **Step 1: 写失败的最小 smoke 测试**

创建 `tests/VisualTests.cs`：

```csharp
using System;
using System.Drawing;
using System.IO;
using DrawioOleServer;

static class VisualTests
{
    public static int Run()
    {
        string baseDir = AppDomain.CurrentDomain.BaseDirectory;
        string sampleXml = File.ReadAllText(Path.Combine(baseDir, "fixtures", "sample.drawio"));
        string svg1; byte[] png1;
        RunTests.Assert(PreviewRenderer.RenderSvgAndPng(sampleXml, 30000, out svg1, out png1),
            "RenderSvgAndPng(sample) returned false");
        RunTests.Assert(!string.IsNullOrEmpty(svg1) && svg1.Contains("<svg"), "sample SVG missing");
        RunTests.Assert(png1 != null && png1.Length > 8 && png1[0] == 0x89 && png1[1] == 0x50, "sample PNG signature missing");
        int w1, h1;
        using (var ms = new MemoryStream(png1))
        using (var img = Image.FromStream(ms)) { w1 = img.Width; h1 = img.Height; }
        RunTests.Assert(w1 > 400 && h1 > 400, "sample PNG too small: " + w1 + "x" + h1);

        string tinyXml = "<mxfile host=\"test\"><diagram id=\"d\" name=\"d\"><mxGraphModel><root>" +
            "<mxCell id=\"0\"/><mxCell id=\"1\" parent=\"0\"/>" +
            "<mxCell id=\"2\" value=\"X\" style=\"rounded=1;html=1;\" vertex=\"1\" parent=\"1\">" +
            "<mxGeometry x=\"0\" y=\"0\" width=\"80\" height=\"40\" as=\"geometry\"/></mxCell>" +
            "</root></mxGraphModel></diagram></mxfile>";
        string svg2; byte[] png2;
        RunTests.Assert(PreviewRenderer.RenderSvgAndPng(tinyXml, 30000, out svg2, out png2),
            "RenderSvgAndPng(tiny) returned false");
        RunTests.Assert(!string.Equals(svg1, svg2, StringComparison.Ordinal), "second export returned stale SVG");
        int w2, h2;
        using (var ms = new MemoryStream(png2))
        using (var img = Image.FromStream(ms)) { w2 = img.Width; h2 = img.Height; }
        RunTests.Assert(w2 < w1 / 2 && h2 < h1 / 2, "second export returned stale PNG size: " + w2 + "x" + h2);
        Console.WriteLine("  OK paired SVG/PNG export " + svg1.Length + " chars, " + png1.Length + " bytes");
        return 0;
    }
}
```

修改 `tests/RunTests.cs` 的 map，在 `editprop` 项后加入 `visual` 映射（不要加入 `names` 的 `all` 数组）：

```csharp
            { "reopen", "ReopenTests" }, { "realfile", "RealFileTests" }, { "editprop", "EditPropagationTests" },
            { "visual", "VisualTests" }, { "boundary", "BoundaryTests" }, { "comedge", "ComBoundaryTests" }
```

- [ ] **Step 2: 构建并确认测试失败**

Run:
```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File E:\OLE\build.ps1 -Target Tests
```
Expected: 构建失败，`PreviewRenderer` 缺少 `RenderSvgAndPng` 定义（CS0117）。

- [ ] **Step 3: 实现 `RenderSvgAndPng`**

在 `src/DrawioOleServer/PreviewRenderer.cs` 中，紧接现有 `RenderSvg` 方法之后加入：

```csharp
        public static bool RenderSvgAndPng(string xml, int timeoutMs, out string svg, out byte[] png)
        {
            string resultSvg = null;
            byte[] resultPng = null;
            Program.RunOnSta(() =>
            {
                try
                {
                    Ensure(timeoutMs);
                    s_bridge.RequestInitialLoad(xml ?? OleStorage.DefaultDiagramXml);
                    s_bridge.WaitForLoad(timeoutMs);
                    resultSvg = s_bridge.ExportSvg(timeoutMs);
                    resultPng = s_bridge.ExportPng(timeoutMs);
                }
                catch (Exception ex) { Program.LogWrite("PreviewRenderer error: " + ex.Message); }
            });
            svg = resultSvg;
            png = resultPng;
            return !string.IsNullOrEmpty(svg) && png != null && png.Length > 0;
        }
```

- [ ] **Step 4: 重建并验证 smoke 测试通过**

Run:
```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File E:\OLE\build.ps1 -Target Tests
$env:DRAWIO_OLE_DIAG='1'; & E:\OLE\out\DrawioOleServer.Tests.exe visual; $code=$LASTEXITCODE; Remove-Item Env:DRAWIO_OLE_DIAG -ErrorAction SilentlyContinue; exit $code
```
Expected: 输出 `OK paired SVG/PNG export ...`、`PASS VisualTests`、`ALL PASS`，退出码 0。

- [ ] **Step 5: 提交**

```powershell
git add src/DrawioOleServer/PreviewRenderer.cs tests/VisualTests.cs tests/RunTests.cs
$msg = Join-Path $env:TEMP 'ole-commit-msg.txt'
$utf8 = New-Object System.Text.UTF8Encoding($false)
[IO.File]::WriteAllText($msg, "test: 增加隐藏渲染器 SVG/PNG 成对导出与 visual 套件入口`n`n- PreviewRenderer.RenderSvgAndPng 复用同一 WebView2 会话导出官方 SVG 与 PNG`n- 新增 visual 测试映射与成对导出/连续加载 smoke 测试`n", $utf8)
git -c i18n.commitEncoding=UTF-8 commit -F $msg
Remove-Item $msg -Force -ErrorAction SilentlyContinue
```

---

### Task 2: 实现视觉比较引擎、双指标与报告产物

**Files:**
- Modify: `tests/VisualTests.cs`（用完整引擎替换 Task 1 的 smoke 代码）
- Test: 同名套件内置 synthetic self-tests 与 `sample.drawio` 首个真实用例

**Interfaces:**
- Consumes: `PreviewRenderer.RenderSvgAndPng(string,int,out string,out byte[])`、`SvgNetPreviewConverter.Convert(string,byte[],Native.SIZE)`、`Native.SetEnhMetaFileBits`、`Native.PlayEnhMetaFile`、`Native.DeleteEnhMetaFile`、`RunTests.Assert`。
- Produces: `VisualTests.Run()`；内部 `VisualCase`、`Metrics`、`CompareBitmaps(Bitmap,Bitmap,double,out Bitmap)`、`RunCase(VisualCase,string,string,out string)`，后续任务只编辑 `Cases` 数组并新增夹具文件。

- [ ] **Step 1: 写入完整比较引擎与自检代码**

将 `tests/VisualTests.cs` 完整替换为以下内容（`Cases` 初始仅含 `sample.drawio`；后续任务会向数组追加条目）：

```csharp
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
            Description = "现有火车控制系统全图，综合图形、中文粗体与布局" }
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
```

- [ ] **Step 2: 构建并运行自检与 sample 用例**

Run:
```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File E:\OLE\build.ps1 -Target Tests
$env:DRAWIO_OLE_DIAG='1'; & E:\OLE\out\DrawioOleServer.Tests.exe visual; $code=$LASTEXITCODE; Remove-Item Env:DRAWIO_OLE_DIAG -ErrorAction SilentlyContinue; exit $code
```
Expected: 输出 `OK comparison self-tests`、`OK ... sample | diff=... | ssim=...`、`PASS VisualTests`、`ALL PASS`；`out\visual-report\summary.txt` 与 `out\visual-report\sample\` 下生成 `reference.png`、`emf.png`、`diff.png`、`compare.png`、`metrics.txt`。如果 `sample` 因现有视觉差异失败，先用 `compare.png`/`diff.png` 定位；在 `thresholds` 校准前，任何缺失/明显错位都应先修复实现（而不是先放宽阈值），修复后重新跑本条命令直到通过。

- [ ] **Step 3: 提交**

```powershell
git add tests/VisualTests.cs
$msg = Join-Path $env:TEMP 'ole-commit-msg.txt'
$utf8 = New-Object System.Text.UTF8Encoding($false)
[IO.File]::WriteAllText($msg, "test: 实现 SVG/EMF 视觉比较引擎与报告输出`n`n- 新增像素差异率、11x11 高斯 SSIM、白底归一化与 EMF 回放`n- 输出 reference/emf/diff/compare 图与 metrics/summary 报告`n- 内置一致/错位/容差/透明合成/尺寸不一致/缺失夹具自检`n", $utf8)
git -c i18n.commitEncoding=UTF-8 commit -F $msg
Remove-Item $msg -Force -ErrorAction SilentlyContinue
```

---

### Task 3: 添加几何类夹具（6 个）并注册用例

**Files:**
- Modify: `.gitignore`
- Create: `fixtures/visual/shapes-basic.drawio`
- Create: `fixtures/visual/edges-arrows.drawio`
- Create: `fixtures/visual/edges-dashed-curves.drawio`
- Create: `fixtures/visual/paths-curves.drawio`
- Create: `fixtures/visual/transforms-rotation.drawio`
- Create: `fixtures/visual/shapes-overlap.drawio`
- Modify: `tests/VisualTests.cs`（向 `Cases` 追加 6 项）

**Interfaces:**
- Consumes: `RunCase` 从 `out\fixtures\<File>` 读取 UTF-8 `.drawio` XML；`build.ps1` 自动递归拷贝 `fixtures/` 到 `out\fixtures\`。
- Produces: 6 个可重复运行的几何视觉用例。

**夹具统一格式**

每个文件使用下列 XML 外壳（`{id}` / `{name}` 替换为文件名去掉 `.drawio`；默认 `pageWidth="420" pageHeight="300"`，`transforms-rotation` 用 `pageWidth="420" pageHeight="300"`，`shapes-overlap` 用 420x260）：

```xml
<mxfile host="app.diagrams.net" modified="2027-01-02T00:00:00.000Z" agent="visual-test" version="33.0.9" type="device">
  <diagram id="vis-{id}" name="{name}">
    <mxGraphModel dx="1000" dy="700" grid="0" gridSize="10" guides="1" tooltips="1" connect="1" arrows="1" fold="1" page="1" pageScale="1" pageWidth="420" pageHeight="300" math="0" shadow="0">
      <root>
        <mxCell id="0" />
        <mxCell id="1" parent="0" />
        <!-- CELLS -->
      </root>
    </mxGraphModel>
  </diagram>
</mxfile>
```

下方简写展开规则：
- `V(id, value, style, x, y, w, h)` 展开为：
  `<mxCell id="ID" value="VALUE" style="STYLE" vertex="1" parent="1"><mxGeometry x="X" y="Y" width="W" height="H" as="geometry"/></mxCell>`
- `E(id, value, style, source, target)` 展开为（无额外折点时）：
  `<mxCell id="ID" value="VALUE" style="STYLE" edge="1" parent="1" source="SOURCE" target="TARGET"><mxGeometry relative="1" as="geometry"/></mxCell>`
- `E(id, value, style, source, target, points)` 展开为把 `<mxGeometry relative="1" as="geometry"/>` 替换为：
  `<mxGeometry relative="1" as="geometry"><Array as="points"><mxPoint x="P1X" y="P1Y"/><mxPoint x="P2X" y="P2Y"/></Array></mxGeometry>`（按 `points` 中坐标依次生成 `mxPoint`）。
- 所有 `value` / `style` 属性中的 `&`、`<`、`>`、`"` 按 XML 规则转义；这里列出的字符串是**解码后的属性值**。

- [ ] **Step 1: 生成 6 个夹具文件**

`fixtures/visual/shapes-basic.drawio`：
```text
V(r1, "", "rounded=1;whiteSpace=wrap;html=1;fillColor=#dae8fc;strokeColor=#6c8ebf;strokeWidth=2;", 20, 20, 120, 60)
V(r2, "", "rounded=0;whiteSpace=wrap;html=1;fillColor=#d5e8d4;strokeColor=#82b366;", 170, 20, 100, 60)
V(e1, "", "ellipse;whiteSpace=wrap;html=1;fillColor=#ffe6cc;strokeColor=#d79b00;", 300, 20, 90, 60)
V(d1, "", "rhombus;whiteSpace=wrap;html=1;fillColor=#f8cecc;strokeColor=#b85450;", 30, 120, 110, 70)
V(h1, "", "shape=hexagon;perimeter=hexagonPerimeter2;whiteSpace=wrap;html=1;fillColor=#e1d5e7;strokeColor=#9673a6;", 180, 120, 110, 70)
V(t1, "", "triangle;whiteSpace=wrap;html=1;fillColor=#fff2cc;strokeColor=#d6b656;", 320, 120, 80, 70)
```

`fixtures/visual/edges-arrows.drawio`：
```text
V(n1, "Start", "rounded=1;whiteSpace=wrap;html=1;fillColor=#dae8fc;strokeColor=#6c8ebf;fontSize=14;", 20, 30, 90, 50)
V(n2, "End", "rounded=1;whiteSpace=wrap;html=1;fillColor=#d5e8d4;strokeColor=#82b366;fontSize=14;", 290, 30, 90, 50)
V(n3, "Mid", "rounded=1;whiteSpace=wrap;html=1;fillColor=#ffe6cc;strokeColor=#d79b00;fontSize=14;", 155, 190, 90, 50)
E(e1, "block", "endArrow=block;html=1;strokeWidth=2;strokeColor=#333333;fontSize=12;", n1, n2)
E(e2, "open", "endArrow=open;startArrow=classic;html=1;strokeWidth=1;strokeColor=#6c8ebf;fontSize=12;", n1, n3)
E(e3, "", "edgeStyle=orthogonalEdgeStyle;rounded=0;orthogonalLoop=1;jettySize=auto;html=1;endArrow=classic;startArrow=none;strokeWidth=2;strokeColor=#82b366;", n2, n3)
```

`fixtures/visual/edges-dashed-curves.drawio`：
```text
V(a, "A", "rounded=1;whiteSpace=wrap;html=1;fillColor=#dae8fc;strokeColor=#6c8ebf;fontSize=14;", 30, 40, 80, 40)
V(b, "B", "rounded=1;whiteSpace=wrap;html=1;fillColor=#f8cecc;strokeColor=#b85450;fontSize=14;", 290, 40, 80, 50)
V(c, "C", "rounded=1;whiteSpace=wrap;html=1;fillColor=#d5e8d4;strokeColor=#82b366;fontSize=14;", 160, 200, 80, 40)
E(e1, "", "endArrow=classic;html=1;dashed=1;dashPattern=8 4;strokeWidth=2;strokeColor=#333333;", a, b)
E(e2, "", "curved=1;endArrow=open;html=1;strokeColor=#6c8ebf;strokeWidth=2;", a, c, (120,150);(230,120))
E(e3, "", "edgeStyle=orthogonalEdgeStyle;rounded=1;dashed=1;dashPattern=1 2;html=1;strokeWidth=1.5;strokeColor=#82b366;", b, c)
```

`fixtures/visual/paths-curves.drawio`：
```text
V(p1, "Document", "shape=document;whiteSpace=wrap;html=1;boundedLbl=1;fillColor=#dae8fc;strokeColor=#6c8ebf;fontSize=12;", 20, 20, 120, 80)
V(p2, "DB", "shape=cylinder3;whiteSpace=wrap;html=1;boundedLbl=1;backgroundOutline=1;size=15;fillColor=#d5e8d4;strokeColor=#82b366;fontSize=12;", 170, 20, 90, 90)
V(p3, "Callout", "shape=callout;whiteSpace=wrap;html=1;perimeter=calloutPerimeter;position2=0.4;fillColor=#fff2cc;strokeColor=#d6b656;fontSize=12;", 290, 20, 100, 80)
V(p4, "Cloud", "shape=cloud;whiteSpace=wrap;html=1;fillColor=#f8cecc;strokeColor=#b85450;fontSize=12;", 50, 150, 150, 90)
V(p5, "Tape", "shape=tape;whiteSpace=wrap;html=1;fillColor=#e1d5e7;strokeColor=#9673a6;fontSize=12;", 240, 150, 130, 70)
```

`fixtures/visual/transforms-rotation.drawio`：
```text
V(t1, "rot 30", "rounded=0;whiteSpace=wrap;html=1;fillColor=#dae8fc;strokeColor=#6c8ebf;rotation=30;fontSize=14;", 50, 30, 120, 50)
V(t2, "rot -45", "rounded=1;whiteSpace=wrap;html=1;fillColor=#d5e8d4;strokeColor=#82b366;rotation=-45;fontSize=14;", 220, 40, 100, 60)
V(t3, "flipH", "rounded=0;whiteSpace=wrap;html=1;fillColor=#ffe6cc;strokeColor=#d79b00;flipH=1;fontSize=14;", 330, 40, 70, 60)
V(t4, "rot 15", "rounded=1;whiteSpace=wrap;html=1;fillColor=#f8cecc;strokeColor=#b85450;rotation=15;opacity=80;fontSize=14;", 90, 170, 120, 60)
V(t5, "", "rhombus;whiteSpace=wrap;html=1;fillColor=#e1d5e7;strokeColor=#9673a6;rotation=20;", 280, 170, 90, 70)
```

`fixtures/visual/shapes-overlap.drawio`：
```text
V(o1, "", "rounded=0;whiteSpace=wrap;html=1;fillColor=#dae8fc;strokeColor=#6c8ebf;strokeWidth=2;", 40, 40, 150, 100)
V(o2, "", "ellipse;whiteSpace=wrap;html=1;fillColor=#f8cecc;strokeColor=#b85450;strokeWidth=2;", 120, 75, 150, 95)
V(o3, "", "rounded=1;whiteSpace=wrap;html=1;fillColor=#d5e8d4;strokeColor=#82b366;strokeWidth=2;", 210, 110, 130, 80)
V(o4, "Z-Order", "text;html=1;strokeColor=none;fillColor=none;align=center;verticalAlign=middle;fontSize=18;fontStyle=1;fontColor=#333333;", 140, 125, 120, 40)
```

- [ ] **Step 2: 注册 6 个用例**

在 `tests/VisualTests.cs` 的 `Cases` 数组 `sample` 项之后追加：

```csharp
        new VisualCase { Id = "shapes-basic", Name = "基础形状", File = "visual/shapes-basic.drawio",
            Description = "矩形/圆角矩形/椭圆/菱形/六边形/三角形、填充与描边" },
        new VisualCase { Id = "edges-arrows", Name = "连线与箭头", File = "visual/edges-arrows.drawio",
            Description = "直线/折线连接、起止箭头、箭头样式与线宽" },
        new VisualCase { Id = "edges-dashed-curves", Name = "虚线曲线", File = "visual/edges-dashed-curves.drawio",
            Description = "虚线/点线、曲线连接、折点与拐点" },
        new VisualCase { Id = "paths-curves", Name = "路径曲线", File = "visual/paths-curves.drawio",
            Description = "文档/圆柱/标注/云/胶带等含曲线轮廓的 draw.io 形状" },
        new VisualCase { Id = "transforms-rotation", Name = "变换旋转", File = "visual/transforms-rotation.drawio",
            Description = "旋转、翻转与透明度叠加的变换" },
        new VisualCase { Id = "shapes-overlap", Name = "叠放层级", File = "visual/shapes-overlap.drawio",
            Description = "重叠形状、z-order 与叠放文字" },
```

- [ ] **Step 3: 更新 `.gitignore` 放行视觉夹具**

在 `.gitignore` 的 `!fixtures/*.drawio` 行之后加入：

```gitignore
!fixtures/**/*.drawio
```

- [ ] **Step 4: 构建并运行 visual 套件**

Run:
```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File E:\OLE\build.ps1 -Target Tests
$env:DRAWIO_OLE_DIAG='1'; & E:\OLE\out\DrawioOleServer.Tests.exe visual; $code=$LASTEXITCODE; Remove-Item Env:DRAWIO_OLE_DIAG -ErrorAction SilentlyContinue; exit $code
```
Expected: 7 个用例全部通过（默认阈值 `MaxDiffRatio=0.15`、`MinSsim=0.70`），`out\visual-report\summary.txt` 列出 7 个 PASS 行。

若某几何夹具失败：打开 `out\visual-report\<id>\compare.png` / `diff.png` 定位差异；若属于真实渲染缺失（例如形状/变换/虚线未画出），先修复 `src/DrawioOleServer/PreviewConverter.cs` 的预处理或转换逻辑，并在 `tests/PreviewTests.cs` 增加最小回归断言；修复后重跑本条命令直到全绿。不得用放宽阈值掩盖明显缺失。完成后清理临时对比截图以外的调试文件。

- [ ] **Step 5: 提交**

```powershell
git add .gitignore fixtures/visual tests/VisualTests.cs src/DrawioOleServer/PreviewConverter.cs tests/PreviewTests.cs
$msg = Join-Path $env:TEMP 'ole-commit-msg.txt'
$utf8 = New-Object System.Text.UTF8Encoding($false)
[IO.File]::WriteAllText($msg, "test: 添加几何类视觉回归夹具与用例`n`n- 新增 shapes/edges/paths/transforms/overlap 六个 draw.io 视觉夹具`n- 注册 visual 用例并放行 fixtures/visual/*.drawio`n", $utf8)
git -c i18n.commitEncoding=UTF-8 commit -F $msg
Remove-Item $msg -Force -ErrorAction SilentlyContinue
```
（若本任务未改动 `PreviewConverter.cs` / `PreviewTests.cs`，从 `git add` 中删掉对应路径。）

---

### Task 4: 添加颜色、透明度、渐变、线型夹具（5 个）并注册用例

**Files:**
- Create: `fixtures/visual/colors-basic.drawio`
- Create: `fixtures/visual/colors-adaptive.drawio`
- Create: `fixtures/visual/opacity-transparency.drawio`
- Create: `fixtures/visual/gradients.drawio`
- Create: `fixtures/visual/stroke-styles.drawio`
- Modify: `tests/VisualTests.cs`

**Interfaces:**
- Consumes: 同 Task 3 的 `.drawio` 夹具格式与 `RunCase`。
- Produces: 5 个颜色/描边/透明度视觉用例。

- [ ] **Step 1: 生成 5 个夹具文件**

`fixtures/visual/colors-basic.drawio`：
```text
V(c1, "", "rounded=0;whiteSpace=wrap;html=1;fillColor=#000000;strokeColor=none;", 20, 20, 80, 60)
V(c2, "", "rounded=0;whiteSpace=wrap;html=1;fillColor=#ffffff;strokeColor=#000000;strokeWidth=2;", 120, 20, 80, 60)
V(c3, "", "rounded=0;whiteSpace=wrap;html=1;fillColor=#f8cecc;strokeColor=#b85450;", 220, 20, 80, 60)
V(c4, "Text", "rounded=1;whiteSpace=wrap;html=1;fillColor=#dae8fc;strokeColor=#6c8ebf;fontColor=#1a237e;fontSize=14;", 320, 20, 80, 60)
V(c5, "Dark Box", "rounded=0;whiteSpace=wrap;html=1;fillColor=#231f20;strokeColor=#231f20;fontColor=#ffffff;fontSize=14;", 40, 130, 150, 70)
V(c6, "Gray", "rounded=1;whiteSpace=wrap;html=1;fillColor=#e0e0e0;strokeColor=#666666;strokeWidth=3;fontSize=14;", 230, 130, 150, 70)
```

`fixtures/visual/colors-adaptive.drawio`：
```text
V(a1, "Light", "rounded=1;whiteSpace=wrap;html=1;fillColor=#ffffff;strokeColor=#000000;fontColor=#000000;fontSize=16;", 20, 20, 120, 60)
V(a2, "Dark", "rounded=1;whiteSpace=wrap;html=1;fillColor=#231f20;strokeColor=#231f20;fontColor=#ffffff;fontSize=16;", 170, 20, 120, 60)
V(a3, "Adaptive", "rounded=0;whiteSpace=wrap;html=1;fillColor=#dae8fc;strokeColor=#6c8ebf;fontColor=#333333;fontSize=16;", 40, 120, 140, 60)
V(a4, "Accent", "ellipse;whiteSpace=wrap;html=1;fillColor=#ffe6cc;strokeColor=#d79b00;fontColor=#333333;fontSize=16;", 230, 120, 140, 60)
E(a5, "", "endArrow=classic;html=1;strokeColor=#333333;strokeWidth=2;", a3, a4)
```

`fixtures/visual/opacity-transparency.drawio`：
```text
V(p1, "", "rounded=0;whiteSpace=wrap;html=1;fillColor=#dae8fc;strokeColor=#6c8ebf;opacity=50;", 30, 30, 140, 90)
V(p2, "", "rounded=0;whiteSpace=wrap;html=1;fillColor=#f8cecc;strokeColor=#b85450;opacity=100;", 100, 75, 140, 90)
V(p3, "", "rounded=1;whiteSpace=wrap;html=1;fillColor=#d5e8d4;strokeColor=#82b366;fillOpacity=40;strokeOpacity=100;", 250, 30, 110, 80)
V(p4, "", "rounded=0;whiteSpace=wrap;html=1;fillColor=#ffe6cc;strokeColor=#d79b00;strokeOpacity=30;strokeWidth=4;", 60, 180, 160, 70)
V(p5, "50%", "text;html=1;strokeColor=none;fillColor=none;opacity=50;fontSize=18;fontColor=#333333;", 270, 180, 90, 50)
```

`fixtures/visual/gradients.drawio`：
```text
V(g1, "", "rounded=0;whiteSpace=wrap;html=1;fillColor=#dae8fc;gradientColor=#7ea6e0;gradientDirection=south;strokeColor=#6c8ebf;", 20, 20, 150, 90)
V(g2, "", "rounded=1;whiteSpace=wrap;html=1;fillColor=#d5e8d4;gradientColor=#97d077;gradientDirection=east;strokeColor=#82b366;", 200, 20, 150, 90)
V(g3, "", "ellipse;whiteSpace=wrap;html=1;fillColor=#ffe6cc;gradientColor=#ffa94d;gradientDirection=radial;strokeColor=#d79b00;", 60, 150, 110, 90)
V(g4, "", "rounded=0;whiteSpace=wrap;html=1;fillColor=#e1d5e7;gradientColor=#b39ddb;gradientDirection=north;strokeColor=#9673a6;", 230, 150, 130, 80)
```

`fixtures/visual/stroke-styles.drawio`：
```text
V(slo, "", "rounded=0;whiteSpace=wrap;html=1;fillColor=none;strokeColor=none;", 20, 30, 1, 1)
V(shi, "", "rounded=0;whiteSpace=wrap;html=1;fillColor=none;strokeColor=none;", 400, 30, 1, 1)
E(l1, "", "endArrow=none;html=1;strokeWidth=2;dashed=1;dashPattern=12 6;strokeColor=#333333;", slo, shi)
E(l2, "", "endArrow=none;html=1;strokeWidth=2;dashed=1;dashPattern=2 4;strokeColor=#b85450;", slo, shi, (20,90);(400,90))
E(l3, "", "endArrow=none;html=1;strokeWidth=6;strokeColor=#6c8ebf;", slo, shi, (20,145);(400,145))
E(l4, "", "endArrow=none;html=1;strokeWidth=8;rounded=1;dashPattern=1 4;dashed=1;strokeColor=#82b366;", slo, shi, (20,200);(400,200))
V(sr1, "", "rounded=1;whiteSpace=wrap;html=1;fillColor=#ffffff;strokeColor=#6c8ebf;strokeWidth=4;", 60, 230, 130, 55)
V(se1, "", "ellipse;whiteSpace=wrap;html=1;fillColor=#ffe6cc;strokeColor=#d79b00;strokeWidth=5;dashed=1;dashPattern=4 3;", 250, 230, 110, 55)
```
（`l2` 的两个端点在 90 行；`l1` 直接连接 `slo`/`shi` 的 y=30；其余按 points 坐标走。）

- [ ] **Step 2: 注册用例**

在 `Cases` 数组中 `shapes-overlap` 之后追加：

```csharp
        new VisualCase { Id = "colors-basic", Name = "基础颜色", File = "visual/colors-basic.drawio",
            Description = "深色/浅色填充、黑白描边、文字颜色与圆角" },
        new VisualCase { Id = "colors-adaptive", Name = "自适应颜色", File = "visual/colors-adaptive.drawio",
            Description = "draw.io 33 light-dark()/var(--ge-adaptive-fg) 浅色主题解析" },
        new VisualCase { Id = "opacity-transparency", Name = "透明度", File = "visual/opacity-transparency.drawio",
            Description = "整体透明度、fillOpacity、strokeOpacity 与半透明叠加" },
        new VisualCase { Id = "gradients", Name = "渐变", File = "visual/gradients.drawio",
            Description = "线性/径向/方向渐变填充与描边" },
        new VisualCase { Id = "stroke-styles", Name = "线型线帽", File = "visual/stroke-styles.drawio",
            Description = "多种虚线模式、粗线宽、圆角与虚线形状描边" },
```

- [ ] **Step 3: 运行 visual 套件并处理差异**

Run:
```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File E:\OLE\build.ps1 -Target Tests
$env:DRAWIO_OLE_DIAG='1'; & E:\OLE\out\DrawioOleServer.Tests.exe visual; $code=$LASTEXITCODE; Remove-Item Env:DRAWIO_OLE_DIAG -ErrorAction SilentlyContinue; exit $code
```
Expected: 12 个用例全部通过。若颜色/透明度/渐变/线型夹具失败，按 Task 3 Step 4 的方法从 `compare.png`/`diff.png` 定位；若 SVG.NET 不支持某属性，先在 `PreviewConverter.PreprocessSvg` 中归一化/改写为可解析的等价 SVG 属性并加 `PreviewTests` 回归，修复到全绿再提交；不得跳过夹具或加豁免。

- [ ] **Step 4: 提交**

```powershell
git add fixtures/visual tests/VisualTests.cs src/DrawioOleServer/PreviewConverter.cs tests/PreviewTests.cs
$msg = Join-Path $env:TEMP 'ole-commit-msg.txt'
$utf8 = New-Object System.Text.UTF8Encoding($false)
[IO.File]::WriteAllText($msg, "test: 添加颜色/透明度/渐变/线型视觉夹具`n`n- 新增 colors-adaptive、opacity、gradients、stroke-styles 等五个夹具`n- 修复夹具暴露的视觉差异并注册用例`n", $utf8)
git -c i18n.commitEncoding=UTF-8 commit -F $msg
Remove-Item $msg -Force -ErrorAction SilentlyContinue
```
（若未改动 `PreviewConverter.cs` / `PreviewTests.cs`，从 `git add` 中删掉对应路径。）

---

### Task 5: 添加文字与图片夹具（7 个）并注册用例

**Files:**
- Create: `fixtures/visual/text-latin.drawio`
- Create: `fixtures/visual/text-cjk-fonts.drawio`
- Create: `fixtures/visual/text-multiline-align.drawio`
- Create: `fixtures/visual/text-bold-whole.drawio`
- Create: `fixtures/visual/text-bold-rich.drawio`
- Create: `fixtures/visual/text-size-small-large.drawio`
- Create: `fixtures/visual/images-datauri.drawio`
- Modify: `tests/VisualTests.cs`

**Interfaces:**
- Consumes: 同 Task 3 的 `.drawio` 夹具格式与 `RunCase`。
- Produces: 7 个文字/图片视觉用例，总数达到 19（sample + 18 新夹具）。

- [ ] **Step 1: 生成 7 个夹具文件**

`fixtures/visual/text-latin.drawio`（`value` 列的实际文本）：
```text
V(t1, "Helvetica 123 ABC xyz", "text;html=1;strokeColor=none;fillColor=none;align=left;verticalAlign=middle;fontSize=20;fontFamily=Helvetica;fontColor=#222222;", 20, 20, 380, 34)
V(t2, "Arial 123 ABC xyz", "text;html=1;strokeColor=none;fillColor=none;align=left;verticalAlign=middle;fontSize=20;fontFamily=Arial;fontColor=#222222;", 20, 62, 380, 34)
V(t3, "Times New Roman 123", "text;html=1;strokeColor=none;fillColor=none;align=left;verticalAlign=middle;fontSize=20;fontFamily=Times New Roman;fontColor=#222222;", 20, 104, 380, 34)
V(t4, "Courier New 123", "text;html=1;strokeColor=none;fillColor=none;align=left;verticalAlign=middle;fontSize=20;fontFamily=Courier New;fontColor=#222222;", 20, 146, 380, 34)
V(t5, "Verdana 123 ABC", "text;html=1;strokeColor=none;fillColor=none;align=left;verticalAlign=middle;fontSize=20;fontFamily=Verdana;fontColor=#222222;", 20, 188, 380, 34)
V(t6, "Tahoma 123 ABC", "text;html=1;strokeColor=none;fillColor=none;align=left;verticalAlign=middle;fontSize=20;fontFamily=Tahoma;fontColor=#222222;", 20, 230, 380, 34)
```

`fixtures/visual/text-cjk-fonts.drawio`：
```text
V(t1, "微软雅黑：系统设置", "text;html=1;strokeColor=none;fillColor=none;align=left;verticalAlign=middle;fontSize=20;fontFamily=Microsoft YaHei;fontColor=#222222;", 20, 15, 380, 36)
V(t2, "宋体：系统设置", "text;html=1;strokeColor=none;fillColor=none;align=left;verticalAlign=middle;fontSize=20;fontFamily=SimSun;fontColor=#222222;", 20, 55, 380, 36)
V(t3, "黑体：系统设置", "text;html=1;strokeColor=none;fillColor=none;align=left;verticalAlign=middle;fontSize=20;fontFamily=SimHei;fontColor=#222222;", 20, 95, 380, 36)
V(t4, "楷体：系统设置", "text;html=1;strokeColor=none;fillColor=none;align=left;verticalAlign=middle;fontSize=20;fontFamily=KaiTi;fontColor=#222222;", 20, 135, 380, 36)
V(t5, "仿宋：系统设置", "text;html=1;strokeColor=none;fillColor=none;align=left;verticalAlign=middle;fontSize=20;fontFamily=FangSong;fontColor=#222222;", 20, 175, 380, 36)
V(t6, "等线：系统设置", "text;html=1;strokeColor=none;fillColor=none;align=left;verticalAlign=middle;fontSize=20;fontFamily=DengXian;fontColor=#222222;", 20, 215, 380, 36)
```

`fixtures/visual/text-multiline-align.drawio`（值中的 `First line<br>Second line` 按 XML 转义为 `First line&lt;br&gt;Second line`）：
```text
V(t1, "First line<br>Second line", "rounded=0;whiteSpace=wrap;html=1;fillColor=#ffffff;strokeColor=#6c8ebf;align=left;verticalAlign=top;fontSize=16;fontColor=#222222;", 20, 30, 120, 90)
V(t2, "First line<br>Second line", "rounded=0;whiteSpace=wrap;html=1;fillColor=#ffffff;strokeColor=#6c8ebf;align=center;verticalAlign=middle;fontSize=16;fontColor=#222222;", 150, 30, 120, 90)
V(t3, "First line<br>Second line", "rounded=0;whiteSpace=wrap;html=1;fillColor=#ffffff;strokeColor=#6c8ebf;align=right;verticalAlign=bottom;fontSize=16;fontColor=#222222;", 280, 30, 120, 90)
V(t4, "Long wrapped text across multiple lines in center", "text;html=1;whiteSpace=wrap;rounded=0;strokeColor=#b85450;fillColor=#f8cecc;align=center;verticalAlign=middle;fontSize=16;fontFamily=Microsoft YaHei;fontColor=#222222;", 60, 155, 140, 90)
V(t5, "居中文字<br>第二行", "text;html=1;whiteSpace=wrap;rounded=0;strokeColor=#82b366;fillColor=#d5e8d4;align=center;verticalAlign=middle;fontSize=16;fontFamily=Microsoft YaHei;fontColor=#222222;", 240, 155, 120, 90)
```

`fixtures/visual/text-bold-whole.drawio`：
```text
V(t1, "System 系统 常规", "text;html=1;strokeColor=none;fillColor=none;align=left;verticalAlign=middle;fontSize=24;fontFamily=Microsoft YaHei;fontStyle=0;fontColor=#222222;", 20, 15, 380, 42)
V(t2, "System 系统 加粗", "text;html=1;strokeColor=none;fillColor=none;align=left;verticalAlign=middle;fontSize=24;fontFamily=Microsoft YaHei;fontStyle=1;fontColor=#222222;", 20, 65, 380, 42)
V(t3, "Helvetica Regular 123", "text;html=1;strokeColor=none;fillColor=none;align=left;verticalAlign=middle;fontSize=24;fontFamily=Helvetica;fontStyle=0;fontColor=#222222;", 20, 120, 380, 42)
V(t4, "Helvetica Bold 123", "text;html=1;strokeColor=none;fillColor=none;align=left;verticalAlign=middle;fontSize=24;fontFamily=Helvetica;fontStyle=1;fontColor=#222222;", 20, 170, 380, 42)
V(t5, "Arial Bold ABC", "text;html=1;strokeColor=none;fillColor=none;align=left;verticalAlign=middle;fontSize=24;fontFamily=Arial;fontStyle=1;fontColor=#222222;", 20, 220, 380, 42)
```

`fixtures/visual/text-bold-rich.drawio`（`value` 列为解码后的 HTML 字符串，写入 XML 时整体做 XML 转义）：
```text
V(r1, "Normal <b>Bold</b> Normal", "text;html=1;whiteSpace=nowrap;strokeColor=none;fillColor=none;align=left;verticalAlign=middle;fontSize=24;fontFamily=Microsoft YaHei;fontColor=#222222;", 20, 15, 380, 42)
V(r2, "<b>完全粗体 Full Bold</b>", "text;html=1;whiteSpace=nowrap;strokeColor=none;fillColor=none;align=left;verticalAlign=middle;fontSize=24;fontFamily=Microsoft YaHei;fontColor=#222222;", 20, 65, 380, 42)
V(r3, "粗<strong>Strong</strong>细", "text;html=1;whiteSpace=nowrap;strokeColor=none;fillColor=none;align=left;verticalAlign=middle;fontSize=24;fontFamily=Microsoft YaHei;fontColor=#222222;", 20, 115, 380, 42)
V(r4, "前 <span style='font-weight: bold;'>SpanBold</span> 后", "text;html=1;whiteSpace=nowrap;strokeColor=none;fillColor=none;align=left;verticalAlign=middle;fontSize=24;fontFamily=Microsoft YaHei;fontColor=#222222;", 20, 165, 380, 42)
V(r5, "<b>System 123</b> 常规 Regular", "text;html=1;whiteSpace=nowrap;strokeColor=none;fillColor=none;align=left;verticalAlign=middle;fontSize=24;fontFamily=Helvetica;fontColor=#222222;", 20, 215, 380, 42)
```

`fixtures/visual/text-size-small-large.drawio`：
```text
V(t1, "9px 系统 Small", "text;html=1;strokeColor=none;fillColor=none;align=left;verticalAlign=middle;fontSize=9;fontFamily=Microsoft YaHei;fontColor=#222222;", 20, 15, 380, 20)
V(t2, "10px 系统 Small", "text;html=1;strokeColor=none;fillColor=none;align=left;verticalAlign=middle;fontSize=10;fontFamily=Microsoft YaHei;fontColor=#222222;", 20, 38, 380, 22)
V(t3, "11px 系统 Small", "text;html=1;strokeColor=none;fillColor=none;align=left;verticalAlign=middle;fontSize=11;fontFamily=Microsoft YaHei;fontColor=#222222;", 20, 63, 380, 24)
V(t4, "12px 系统 Small", "text;html=1;strokeColor=none;fillColor=none;align=left;verticalAlign=middle;fontSize=12;fontFamily=Microsoft YaHei;fontColor=#222222;", 20, 90, 380, 26)
V(t5, "24px 系统 Large", "text;html=1;strokeColor=none;fillColor=none;align=left;verticalAlign=middle;fontSize=24;fontFamily=Microsoft YaHei;fontColor=#222222;", 20, 125, 380, 40)
V(t6, "32px 系统 Large", "text;html=1;strokeColor=none;fillColor=none;align=left;verticalAlign=middle;fontSize=32;fontFamily=Microsoft YaHei;fontColor=#222222;", 20, 172, 380, 50)
V(t7, "40px 系统 Large", "text;html=1;strokeColor=none;fillColor=none;align=left;verticalAlign=middle;fontSize=40;fontFamily=Microsoft YaHei;fontColor=#222222;", 20, 228, 380, 60)
```

`fixtures/visual/images-datauri.drawio`（已校验的 8x8 PNG：蓝色边框、红色内块、黄色中心；base64 如下）：
```text
V(img1, "", "shape=image;verticalLabelPosition=bottom;verticalAlign=top;imageAspect=0;aspect=fixed;image=data:image/png,iVBORw0KGgoAAAANSUhEUgAAAAgAAAAICAYAAADED76LAAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAAnSURBVChTY5Av3/IfHwYruKaugRWTruD/XWMwJl8BOiZeAW685T8Ac6yQtRaw/w0AAAAASUVORK5CYII=;", 40, 30, 140, 100)
V(img2, "", "shape=image;verticalLabelPosition=bottom;verticalAlign=top;imageAspect=1;aspect=fixed;image=data:image/png,iVBORw0KGgoAAAANSUhEUgAAAAgAAAAICAYAAADED76LAAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAAnSURBVChTY5Av3/IfHwYruKaugRWTruD/XWMwJl8BOiZeAW685T8Ac6yQtRaw/w0AAAAASUVORK5CYII=;", 240, 30, 100, 100)
V(t1, "data URI image scaling", "text;html=1;strokeColor=none;fillColor=none;align=center;verticalAlign=middle;fontSize=16;fontFamily=Microsoft YaHei;fontColor=#222222;", 80, 175, 240, 50)
```

- [ ] **Step 2: 注册用例**

在 `Cases` 数组中 `stroke-styles` 之后追加：

```csharp
        new VisualCase { Id = "text-latin", Name = "拉丁字体", File = "visual/text-latin.drawio",
            Description = "Helvetica/Arial/Times New Roman/Courier New/Verdana/Tahoma 字体映射" },
        new VisualCase { Id = "text-cjk-fonts", Name = "中文字体", File = "visual/text-cjk-fonts.drawio",
            Description = "微软雅黑/宋体/黑体/楷体/仿宋/等线本地化字体映射" },
        new VisualCase { Id = "text-multiline-align", Name = "多行对齐", File = "visual/text-multiline-align.drawio",
            Description = "自动换行、多行文本、左右对齐与垂直对齐" },
        new VisualCase { Id = "text-bold-whole", Name = "整格加粗", File = "visual/text-bold-whole.drawio",
            Description = "整格 fontStyle=1 的中英文粗体与常规并排对比" },
        new VisualCase { Id = "text-bold-rich", Name = "富文本加粗", File = "visual/text-bold-rich.drawio",
            Description = "HTML b/strong/span font-weight 整段与局部加粗" },
        new VisualCase { Id = "text-size-small-large", Name = "字号跨度", File = "visual/text-size-small-large.drawio",
            Description = "9~12px 小字号与 24~40px 大字号" },
        new VisualCase { Id = "images-datauri", Name = "嵌入图片", File = "visual/images-datauri.drawio",
            Description = "data URI 图片与等比/固定缩放" },
```

- [ ] **Step 3: 运行 visual 套件并处理差异**

Run:
```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File E:\OLE\build.ps1 -Target Tests
$env:DRAWIO_OLE_DIAG='1'; & E:\OLE\out\DrawioOleServer.Tests.exe visual; $code=$LASTEXITCODE; Remove-Item Env:DRAWIO_OLE_DIAG -ErrorAction SilentlyContinue; exit $code
```
Expected: 19 个用例全部通过（默认容差下）。若文字/图片夹具失败，按 Task 3 Step 4 查看 `compare.png`/`diff.png` 并修复实现（例如字体映射、富文本 `<b>` 提升、HTML 实体/空白归一化、`<image>` 支持等），必要时在 `tests/PreviewTests.cs` 增加最小回归；修复到全绿后再提交。

- [ ] **Step 4: 提交**

```powershell
git add fixtures/visual tests/VisualTests.cs src/DrawioOleServer/PreviewConverter.cs tests/PreviewTests.cs
$msg = Join-Path $env:TEMP 'ole-commit-msg.txt'
$utf8 = New-Object System.Text.UTF8Encoding($false)
[IO.File]::WriteAllText($msg, "test: 添加文字与图片类视觉回归夹具`n`n- 新增拉丁/中文字体、多行对齐、整格加粗、富文本加粗、字号跨度、data URI 图片夹具`n- 注册至 19 个视觉用例并修复夹具暴露的差异`n", $utf8)
git -c i18n.commitEncoding=UTF-8 commit -F $msg
Remove-Item $msg -Force -ErrorAction SilentlyContinue
```
（若未改动 `PreviewConverter.cs` / `PreviewTests.cs`，从 `git add` 中删掉对应路径。）

---

### Task 6: 新增运行脚本、进程树清理与 acceptance 门禁

**Files:**
- Create: `scripts/test-visual.ps1`
- Modify: `scripts/_test-run.ps1`
- Modify: `scripts/acceptance.ps1`

**Interfaces:**
- Consumes: `Invoke-TestSuite([string[]]$exeArgs, [int]$timeoutSec = 180)` 与 `_test-run.ps1` 的进程启动/超时逻辑；`DrawioOleServer.Tests.exe visual`。
- Produces: `scripts/test-visual.ps1`（独立入口，退出码与套件一致，输出 `Visual report: <path>`）；`$global:LastTestProcessId`（供清理使用）；`acceptance.ps1` 的自动视觉门禁。

- [ ] **Step 1: 在 `_test-run.ps1` 增加进程树清理与最后测试 PID**

在 `Invoke-TestSuite` 函数之前加入：

```powershell
function Stop-ProcessTree([int]$ProcessId) {
  $children = @(Get-CimInstance Win32_Process -Filter "ParentProcessId=$ProcessId" -ErrorAction SilentlyContinue)
  foreach ($child in $children) {
    Stop-ProcessTree -ProcessId $child.ProcessId
  }
  Stop-Process -Id $ProcessId -Force -ErrorAction SilentlyContinue
}
```

在 `Invoke-TestSuite` 内 `$p = [System.Diagnostics.Process]::Start($psi)` 之后加入：

```powershell
    $global:LastTestProcessId = $p.Id
```

将超时分支中的 `$p.Kill()` 及旧清理替换为：

```powershell
    if (-not $p.WaitForExit($timeoutSec * 1000)) {
      Stop-ProcessTree -ProcessId $p.Id
      $p.WaitForExit(5000) | Out-Null
      Get-CimInstance Win32_Process -Filter "Name='DrawioOleServer.exe'" |
        Where-Object { $before -notcontains $_.ProcessId } |
        ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
      throw "Test timeout after ${timeoutSec}s: $($exeArgs -join ' ')"
    }
```

- [ ] **Step 2: 创建 `scripts/test-visual.ps1`（纯 ASCII）**

```powershell
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
. (Join-Path $root 'scripts\_test-run.ps1')
$report = Join-Path $root 'out\visual-report'
try {
  Invoke-TestSuite -exeArgs @('visual') -timeoutSec 300
} finally {
  $testPid = $global:LastTestProcessId
  if ($testPid -and $testPid -gt 0) {
    $stamp = 'drawio-ole-server-wv2-' + $testPid
    Get-CimInstance Win32_Process -Filter "Name='msedgewebview2.exe'" -ErrorAction SilentlyContinue |
      Where-Object { $_.CommandLine -and $_.CommandLine -like ('*' + $stamp + '*') } |
      ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
    $wv2Dir = Join-Path $env:TEMP $stamp
    if (Test-Path $wv2Dir) { Remove-Item $wv2Dir -Recurse -Force -ErrorAction SilentlyContinue }
  }
  Write-Host ('Visual report: ' + $report)
}
```

- [ ] **Step 3: 接入 `scripts/acceptance.ps1`**

将当前位于 `Run-Step 'scripts\test-clipboard.ps1'` 之后的：

```powershell
  . (Join-Path $root 'scripts\_test-run.ps1')
```

移动到 `try {` 之后第一行（`Run-Step 'scripts\setup-dependencies.ps1'` 之前），并在 `Run-Step 'build.ps1'` 之后加入：

```powershell
  Invoke-TestSuite -exeArgs @('visual') -timeoutSec 300
```

（只移动这一行并新增一行；不要改动其他验收步骤顺序。）

- [ ] **Step 4: 验证脚本语法、ASCII 与独立运行**

Run:
```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File E:\OLE\scripts\test-visual.ps1
"TEST_VISUAL_EXIT=$LASTEXITCODE"
$bad = [IO.File]::ReadAllBytes('E:\OLE\scripts\test-visual.ps1') | Where-Object { $_ -gt 127 }
"PS1_NON_ASCII=" + @($bad).Count
Test-Path 'E:\OLE\out\visual-report\summary.txt'
Get-Content 'E:\OLE\out\visual-report\summary.txt' -Encoding UTF8 | Select-Object -Last 3
```
Expected: `TEST_VISUAL_EXIT=0`，`PS1_NON_ASCII=0`，`summary.txt` 存在且最后行为 `RESULT: PASS`；输出包含 `Visual report: E:\OLE\out\visual-report`。同时检查 `scripts\_test-run.ps1` 仍为纯 ASCII。

- [ ] **Step 5: 确认快速单测不受影响**

Run:
```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File E:\OLE\build.ps1 -Target All
$env:DRAWIO_OLE_DIAG='1'; & E:\OLE\out\DrawioOleServer.Tests.exe all | Select-Object -Last 5; $code=$LASTEXITCODE; Remove-Item Env:DRAWIO_OLE_DIAG -ErrorAction SilentlyContinue; exit $code
```
Expected: `ALL PASS`；`all` 输出不包含 `VisualTests`。

- [ ] **Step 6: 提交**

```powershell
git add scripts/test-visual.ps1 scripts/_test-run.ps1 scripts/acceptance.ps1
$msg = Join-Path $env:TEMP 'ole-commit-msg.txt'
$utf8 = New-Object System.Text.UTF8Encoding($false)
[IO.File]::WriteAllText($msg, "test: 新增视觉测试脚本并接入 acceptance 门禁`n`n- scripts/test-visual.ps1 独立运行 visual 套件并输出报告路径`n- _test-run.ps1 超时时递归清理测试进程树并记录最后一测试 PID`n- acceptance.ps1 构建后运行 visual 自动门禁`n", $utf8)
git -c i18n.commitEncoding=UTF-8 commit -F $msg
Remove-Item $msg -Force -ErrorAction SilentlyContinue
```

---

### Task 7: 校准阈值与负向验证

**Files:**
- Modify: `tests/VisualTests.cs`（更新每个 `VisualCase` 的 `MaxDiffRatio`、`MinSsim`）

**Interfaces:**
- Consumes: Task 6 的 `scripts/test-visual.ps1`，`out/visual-report/*/metrics.txt`。
- Produces: 每个用例带实测余量的阈值；记录负向验证结果供文档。

- [ ] **Step 1: 记录当前实测指标**

Run:
```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File E:\OLE\scripts\test-visual.ps1
Get-ChildItem E:\OLE\out\visual-report -Directory | ForEach-Object {
  $m = Get-Content (Join-Path $_.FullName 'metrics.txt') -Encoding UTF8
  $id = $_.Name
  $diff = ($m | Select-String '^diffRatio:').Line
  $ssim = ($m | Select-String '^ssim:').Line
  "$id | $diff | $ssim"
}
```
Expected: 19 个目录均有 `metrics.txt` 且 `result: PASS`。把每个用例的实际 `diffRatio`（记作 `d`）和 `ssim`（记作 `s`）记录下来。

- [ ] **Step 2: 按公式设置每个用例阈值**

对每个 `VisualCase` 条目添加/更新 `MaxDiffRatio` 和 `MinSsim`：

- `MaxDiffRatio = Math.Max(0.002, Math.Round(d * 1.5 + 0.001, 4))`
- `MinSsim = Math.Max(0.50, Math.Round(s - 0.03, 3))`

（`d`、`s` 来自 Step 1 实测值；阈值为常量，直接写入 `Cases` 数组，例如 `MaxDiffRatio = 0.0123, MinSsim = 0.945`。若某用例实测 `d = 0`，阈值取 `0.002`；若 `s` 接近 1，`MinSsim` 最高为 `0.97`。）

加入后先重跑一次确认仍然全部通过：
```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File E:\OLE\build.ps1 -Target Tests
powershell -NoProfile -ExecutionPolicy Bypass -File E:\OLE\scripts\test-visual.ps1
"TEST_VISUAL_EXIT=$LASTEXITCODE"
```
Expected: 退出码 0，`summary.txt` 为 `RESULT: PASS`。

- [ ] **Step 3: 负向验证 A —— 关闭富文本加粗提升**

Temporarily change `src/DrawioOleServer/PreviewConverter.cs` in `PreprocessSvg`：

```csharp
            // PromoteHtmlTextFormatting(xdoc);
```

Run:
```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File E:\OLE\build.ps1 -Target Tests
$env:DRAWIO_OLE_DIAG='1'; & E:\OLE\out\DrawioOleServer.Tests.exe visual | Select-String -Pattern 'text-bold-rich|RESULT|FAIL '; $code=$LASTEXITCODE; Remove-Item Env:DRAWIO_OLE_DIAG -ErrorAction SilentlyContinue; "NEG_A_EXIT=$code"
git -C E:\OLE checkout -- src/DrawioOleServer/PreviewConverter.cs
```
Expected: `text-bold-rich` 显示 `FAIL`，退出码非 0（记录失败用例与 diff 指标到临时笔记）；随后恢复文件。

- [ ] **Step 4: 负向验证 B —— 关闭自适应颜色归一化**

Temporarily change `XDocument xdoc = XDocument.Parse(NormalizeAdaptiveColors(svg));` to `XDocument xdoc = XDocument.Parse(svg);` in `PreprocessSvg`，build Tests, run visual；Expected: `colors-adaptive` 失败且退出码非 0；然后 `git checkout -- src/DrawioOleServer/PreviewConverter.cs` 恢复并重建 Tests。

- [ ] **Step 5: 负向验证 C —— 关闭本地化字体别名**

Temporarily change the first line inside `RegisterLocalizedFonts()` lock from `if (s_fontsRegistered) return;` to `if (true) return;`（保留一行注释说明临时验证），build Tests, run visual；Expected: 至少 `text-cjk-fonts`、`text-bold-whole`、`text-bold-rich` 中相关夹具失败且退出码非 0；然后 `git checkout -- src/DrawioOleServer/PreviewConverter.cs` 恢复并重建 Tests。

最后重跑 `powershell -NoProfile -ExecutionPolicy Bypass -File E:\OLE\scripts\test-visual.ps1`，Expected: 退出码 0、全部 PASS。

- [ ] **Step 6: 提交阈值与负向验证结论对应的代码**

```powershell
git add tests/VisualTests.cs
$msg = Join-Path $env:TEMP 'ole-commit-msg.txt'
$utf8 = New-Object System.Text.UTF8Encoding($false)
[IO.File]::WriteAllText($msg, "test: 校准视觉回归阈值并完成负向验证`n`n- 根据实测 diffRatio/SSIM 为 19 个用例设置带余量阈值`n- 验证关闭富文本加粗、自适应颜色、字体别名时对应夹具会失败`n", $utf8)
git -c i18n.commitEncoding=UTF-8 commit -F $msg
Remove-Item $msg -Force -ErrorAction SilentlyContinue
```

---

### Task 8: 文档同步与最终定向验证

**Files:**
- Modify: `docs/HANDOVER.md`
- Modify: `docs/AGENT-HANDOVER.md`
- Modify: `docs/acceptance-notes.md`

**Interfaces:**
- Consumes: Task 6/7 的运行脚本、阈值与负向验证结果。
- Produces: 交接文档中的视觉测试说明与验收记录。

- [ ] **Step 1: 更新 `docs/HANDOVER.md`**

在预览相关条目（`SVG.NET 中文字体别名与 fallback 防护` 条目之后）新增一条：

```markdown
- **SVG vs EMF 视觉回归测试**：`DrawioOleServer.Tests.exe visual` 对 `fixtures/visual/*.drawio` 与 `fixtures/sample.drawio` 共 19 个夹具，使用隐藏 WebView2/draw.io 导出官方 PNG 参考与 SVG，再经 `SvgNetPreviewConverter` 转 EMF 并用 `PlayEnhMetaFile` 按参考 PNG 尺寸回放；以像素差异率（`PixelTolerance=32`）与 11×11 高斯 SSIM 双指标判定，阈值集中在 `tests/VisualTests.cs` 的 `Cases`。`scripts/test-visual.ps1` 是独立入口（纯 ASCII，含 300s watchdog 与测试进程树/WebView2 清理映射），`scripts/acceptance.ps1` 在构建后自动运行它作为门禁；报告输出到 `out/visual-report/`（`summary.txt`、每用例 `reference.png`/`emf.png`/`diff.png`/`compare.png`/`metrics.txt`），不纳入版本库。阈值调整需按实测基线留余量并用历史回归（字体别名、富文本加粗、自适应颜色）做负向验证。
```

- [ ] **Step 2: 更新 `docs/AGENT-HANDOVER.md`**

在 `### 3.4 预览与依赖` 的预览条目后新增：

```markdown
- 视觉回归测试：`DrawioOleServer.Tests.exe visual`（`tests/VisualTests.cs`）与 `scripts\test-visual.ps1` 对比 draw.io 官方 PNG 与 EMF 回放图（白底归一化、像素差异率 + 11×11 高斯 SSIM，每用例阈值集中在 `Cases`）；19 个夹具在 `fixtures/visual/` + `fixtures/sample.drawio`；报告输出 `out\visual-report\`；`scripts\acceptance.ps1` 在构建后自动运行该门禁；`DrawioOleServer.Tests.exe all` 不包含 visual 套件。
```

- [ ] **Step 3: 更新 `docs/acceptance-notes.md`**

在文件顶部添加 `## 2027-01-02 SVG vs EMF 视觉回归门禁` 小节，内容必须包含：
- 套件入口、19 个用例、默认/校准阈值说明及报告目录；
- 实跑 `scripts\test-visual.ps1` 结果（`RESULT: PASS`，19 个 PASS）；
- 负向验证 A/B/C 的失败用例名与结果；
- `DrawioOleServer.Tests.exe all` 通过的验证记录；
- 明确未运行完整 `scripts\acceptance.ps1`（除非后续执行者单独请求）。

- [ ] **Step 4: 最终定向验证与清理**

Run:
```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File E:\OLE\build.ps1 -Target All
powershell -NoProfile -ExecutionPolicy Bypass -File E:\OLE\scripts\test-visual.ps1
"TEST_VISUAL_EXIT=$LASTEXITCODE"
$env:DRAWIO_OLE_DIAG='1'; & E:\OLE\out\DrawioOleServer.Tests.exe all | Select-Object -Last 5; $code=$LASTEXITCODE; Remove-Item Env:DRAWIO_OLE_DIAG -ErrorAction SilentlyContinue; "ALL_TESTS_EXIT=$code"
git -C E:\OLE status --short
```
Expected: `test-visual.ps1` 退出码 0，`all` 输出 `ALL PASS`；`git status` 只包含本任务修改的 3 个文档文件（以及如果构建生成未忽略产物则按本计划 Global Constraints 清理，不提交 `out/visual-report`）。
清理临时测试文件：删除 `%TEMP%\opencode` 中本次创建的临时探针/图片（仅本次创建的，不删其他任务文件），并确认没有残留 `DrawioOleServer.exe`/`msedgewebview2.exe` 测试进程。

- [ ] **Step 5: 提交**

```powershell
git add docs/HANDOVER.md docs/AGENT-HANDOVER.md docs/acceptance-notes.md
$msg = Join-Path $env:TEMP 'ole-commit-msg.txt'
$utf8 = New-Object System.Text.UTF8Encoding($false)
[IO.File]::WriteAllText($msg, "docs: 记录 SVG/EMF 视觉回归测试与验收结果`n`n- 更新交接文档运行方式、报告路径与阈值维护说明`n- 在验收记录中补充 19 个视觉用例及负向验证结果`n", $utf8)
git -c i18n.commitEncoding=UTF-8 commit -F $msg
Remove-Item $msg -Force -ErrorAction SilentlyContinue
```

---

## 计划自检记录

- **Spec coverage**：成对导出（Task 1）、比较引擎/双指标/报告（Task 2）、18 个新夹具 + sample（Task 3~5）、脚本/acceptance/进程清理（Task 6）、阈值校准与负向验证（Task 7）、文档与最终验证（Task 8）均覆盖设计文档第 1~11 节。
- **Placeholder scan**：所有代码步骤均有可执行代码/命令；夹具步骤给出实际 cell 定义与展开规则，没有 TBD/TODO。
- **Type consistency**：`VisualCase` 字段 `Id/Name/File/Description/PixelTolerance/MaxDiffRatio/MinSsim`、`RunCase(VisualCase,string,string,out string)`、`CompareBitmaps(Bitmap,Bitmap,double,out Bitmap)`、`RenderSvgAndPng(string,int,out string,out byte[])` 在 Task 1~8 中保持一致。
- **Review Focus**：已把透明合成、尺寸不一致、连续加载串数据、抗锯齿容差、缺失夹具/失败不中断的断言放入 Task 1/2 自检步骤。
