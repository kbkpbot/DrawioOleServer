using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using DrawioOleServer;

static class RealFileTests
{
    public static int Run(string path)
    {
        if (string.IsNullOrEmpty(path) || !File.Exists(path))
            throw new FileNotFoundException("Real diagram file not found", path);
        string outDir = AppDomain.CurrentDomain.BaseDirectory;
        DrawioOleObject obj = new DrawioOleObject();
        int hr = ((IPersistFile)obj).Load(path, 0);
        RunTests.Assert(hr == Native.S_OK, "IPersistFile.Load real file");
        int cells = 0;
        int idx = 0;
        while ((idx = obj.DiagramXml.IndexOf("<mxCell", idx, StringComparison.Ordinal)) >= 0) { cells++; idx += 7; }
        RunTests.Assert(cells >= 30, "Expected >=30 mxCell in real file, got " + cells);
        Console.WriteLine("  OK loaded real file: " + cells + " cells, XML " + obj.DiagramXml.Length + " chars");

        ((IOleObject)obj).DoVerb(Native.OLEIVERB_PRIMARY, IntPtr.Zero, null, 0, IntPtr.Zero, IntPtr.Zero);
        EmbedBridge bridge = null;
        for (int i = 0; i < 100 && bridge == null; i++)
        {
            bridge = EditorWindow.GetBridge(obj);
            if (bridge == null) System.Threading.Thread.Sleep(100);
        }
        RunTests.Assert(bridge != null, "Editor window/bridge created");
        bridge.WaitForLoad(30000);
        string hiddenSvg = PreviewRenderer.RenderSvg(File.ReadAllText(path), 15000);
        RunTests.Assert(!string.IsNullOrEmpty(hiddenSvg) && hiddenSvg.Contains("<svg"), "Hidden draw.io renderer produced SVG");
        Console.WriteLine("  OK hidden renderer SVG " + hiddenSvg.Length + " chars");

        string svg = bridge.ExportSvg(30000);
        RunTests.Assert(!string.IsNullOrEmpty(svg) && svg.Length > 5000, "draw.io SVG export length=" + (svg == null ? 0 : svg.Length));
        File.WriteAllText(Path.Combine(outDir, "realfile-drawio.svg"), svg, System.Text.Encoding.UTF8);
        Console.WriteLine("  OK draw.io SVG " + svg.Length + " chars");

        int sw, sh;
        Svg.SvgDocument sdoc = SvgNetPreviewConverter.PreprocessSvg(svg, out sw, out sh);
        using (var sb = new Bitmap(sw, sh))
        using (Graphics sg = Graphics.FromImage(sb))
        {
            sg.Clear(Color.White);
            sdoc.Draw(sg, new SizeF(sw, sh));
            Console.WriteLine("  preprocessed center pixel=" + sb.GetPixel(406, 266));
            sb.Save(Path.Combine(outDir, "realfile-svgnet-bitmap.png"), ImageFormat.Png);
        }
        Svg.SvgDocument rawDoc = Svg.SvgDocument.FromSvg<Svg.SvgDocument>(svg);
        rawDoc.Width = sw; rawDoc.Height = sh;
        using (var sb2 = new Bitmap(sw, sh))
        using (Graphics sg2 = Graphics.FromImage(sb2))
        {
            sg2.Clear(Color.White);
            rawDoc.Draw(sg2);
            Console.WriteLine("  raw center pixel=" + sb2.GetPixel(406, 266));
            sb2.Save(Path.Combine(outDir, "realfile-svgnet-raw.png"), ImageFormat.Png);
        }

        PreviewResult r = new SvgNetPreviewConverter().Convert(svg, null, new Native.SIZE { cx = 22000, cy = 12000 });
        RunTests.Assert(r.IsVector && r.Emf.Length > 5000, "Vector EMF from real draw.io SVG");
        File.WriteAllBytes(Path.Combine(outDir, "realfile-vector.emf"), r.Emf);

        byte[] png = bridge.ExportPng(30000);
        File.WriteAllBytes(Path.Combine(outDir, "realfile-drawio.png"), png);
        Console.WriteLine("  OK draw.io PNG " + png.Length + " bytes");

        // Render vector EMF at 1x and 4x zoom; render raster PNG scaled to 4x for sharpness comparison
        using (var ms = new MemoryStream(png))
        using (Image img = Image.FromStream(ms))
        {
            int w = img.Width, h = img.Height;
            Console.WriteLine("  diagram px " + w + "x" + h);
            RenderVector(r.Emf, w, h, Path.Combine(outDir, "realfile-vector-1x.png"));
            RenderVector(r.Emf, w * 4, h * 4, Path.Combine(outDir, "realfile-vector-4x.png"));
            using (var big = new Bitmap(w * 4, h * 4))
            using (Graphics g = Graphics.FromImage(big))
            {
                g.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
                g.Clear(Color.White);
                g.DrawImage(img, 0, 0, w * 4, h * 4);
                big.Save(Path.Combine(outDir, "realfile-raster-4x.png"), ImageFormat.Png);
            }
        }
        EditorWindow.CloseIfOwner(obj);
        return 0;
    }

    static void RenderVector(byte[] emf, int w, int h, string path)
    {
        IntPtr hemf = Native.SetEnhMetaFileBits((uint)emf.Length, emf);
        using (var bmp = new Bitmap(w, h))
        using (Graphics g = Graphics.FromImage(bmp))
        {
            g.Clear(Color.White);
            var rc = new Native.RECT { left = 0, top = 0, right = w, bottom = h };
            RunTests.Assert(Native.PlayEnhMetaFile(g.GetHdc(), hemf, ref rc), "PlayEnhMetaFile " + path);
            g.ReleaseHdc();
            bmp.Save(path, ImageFormat.Png);
        }
        Native.DeleteEnhMetaFile(hemf);
    }
}
