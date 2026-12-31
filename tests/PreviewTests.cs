using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.InteropServices;
using DrawioOleServer;

static class PreviewTests
{
    public static int Run()
    {
        PreviewSelfCheck.VerifyDependencies();
        string svg = File.ReadAllText(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "fixtures", "drawio-export.svg"));
        var result = new SvgNetPreviewConverter().Convert(svg, null, new Native.SIZE { cx = 4783, cy = 1613 });
        RunTests.Assert(result.IsVector, "Expected vector EMF");
        RunTests.Assert(result.Emf != null && result.Emf.Length > 1000, "EMF too small: " + (result.Emf == null ? 0 : result.Emf.Length));
        RunTests.Assert(result.Wmf != null && result.Wmf.Length > 100, "WMF too small: " + (result.Wmf == null ? 0 : result.Wmf.Length));

        // Render EMF back to bitmap and assert non-blank (pale blue #dae8fc present)
        IntPtr hemf = Native.SetEnhMetaFileBits((uint)result.Emf.Length, result.Emf);
        RunTests.Assert(hemf != IntPtr.Zero, "SetEnhMetaFileBits");
        using (var bmp = new Bitmap(543, 183))
        using (Graphics g = Graphics.FromImage(bmp))
        {
            g.Clear(Color.White);
            var rc = new Native.RECT { left = 0, top = 0, right = 543, bottom = 183 };
            RunTests.Assert(Native.PlayEnhMetaFile(g.GetHdc(), hemf, ref rc), "PlayEnhMetaFile");
            g.ReleaseHdc();
            bool found = false;
            for (int y = 20; y < 160 && !found; y += 5)
                for (int x = 20; x < 500; x += 5)
                {
                    Color c = bmp.GetPixel(x, y);
                    if (Math.Abs(c.R - 0xda) < 12 && Math.Abs(c.G - 0xe8) < 12 && Math.Abs(c.B - 0xfc) < 12) { found = true; break; }
                }
            RunTests.Assert(found, "EMF should contain the pale-blue rounded rectangle");
            bmp.Save(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "preview-check.png"), ImageFormat.Png);
        }
        Native.DeleteEnhMetaFile(hemf);
        Console.WriteLine("  OK vector EMF " + result.Emf.Length + " bytes");

        // PNG fallback path
        byte[] pngBytes;
        using (var ms = new MemoryStream())
        using (var b = new Bitmap(181, 61))
        using (Graphics g = Graphics.FromImage(b))
        {
            g.Clear(Color.LightBlue);
            b.Save(ms, ImageFormat.Png);
            pngBytes = ms.ToArray();
        }
        var fb = new SvgNetPreviewConverter().Convert("not-valid-svg", pngBytes, new Native.SIZE { cx = 4783, cy = 1613 });
        RunTests.Assert(!fb.IsVector && fb.Emf.Length > 100, "PNG fallback EMF");
        Console.WriteLine("  OK PNG fallback " + fb.Emf.Length + " bytes");

        // Regression: decimal SVG coordinates require System.Numerics.Vectors for SvgUnitConverter
        string decimalSvg = "<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"120\" height=\"60\" viewBox=\"0 0 120 60\">" +
            "<rect x=\"10.5\" y=\"5.5\" width=\"100.25\" height=\"40.75\" fill=\"#6d6e71\" stroke=\"none\"/></svg>";
        int dw, dh;
        Svg.SvgDocument ddoc = SvgNetPreviewConverter.PreprocessSvg(decimalSvg, out dw, out dh);
        using (var db = new Bitmap(dw, dh))
        using (Graphics dg = Graphics.FromImage(db))
        {
            dg.Clear(Color.White);
            ddoc.Draw(dg, new SizeF(dw, dh));
            Color c = db.GetPixel(60, 26);
            RunTests.Assert(Math.Abs(c.R - 0x6d) < 5 && Math.Abs(c.G - 0x6e) < 5 && Math.Abs(c.B - 0x71) < 5,
                "Decimal SVG coordinates render fill (got " + c + ")");
        }
        Console.WriteLine("  OK decimal SVG coordinates render fill");

        // Regression: style values must be escaped before being embedded in SVG attributes
        string hostileXml = "<mxfile><diagram><mxGraphModel><root>" +
            "<mxCell id=\"2\" value=\"A\" style=\"fillColor=#fff&quot; onload=&quot;alert(1);rounded=1;\" vertex=\"1\" parent=\"1\">" +
            "<mxGeometry x=\"10\" y=\"10\" width=\"100\" height=\"50\" as=\"geometry\"/></mxCell>" +
            "</root></mxGraphModel></diagram></mxfile>";
        string escapedSvg = SvgNetPreviewConverter.XmlToSvg(hostileXml);
        var parsed = System.Xml.Linq.XDocument.Parse(escapedSvg);
        var rect = System.Linq.Enumerable.First(parsed.Descendants(), e => e.Name.LocalName == "rect");
        RunTests.Assert(rect.Attribute("onload") == null, "XmlToSvg escapes style values");
        Console.WriteLine("  OK XmlToSvg attribute escaping");

        // Regression: negative viewBox origin must be preserved, not clipped to (0,0)
        string offsetSvg = "<svg xmlns=\"http://www.w3.org/2000/svg\" viewBox=\"-10 -20 100 50\">" +
            "<rect x=\"-10\" y=\"-20\" width=\"100\" height=\"50\" fill=\"#6d6e71\"/></svg>";
        int ow, oh;
        Svg.SvgDocument odoc = SvgNetPreviewConverter.PreprocessSvg(offsetSvg, out ow, out oh);
        RunTests.Assert(Math.Abs(odoc.ViewBox.MinX - (-10)) < 0.01 && Math.Abs(odoc.ViewBox.MinY - (-20)) < 0.01,
            "PreprocessSvg preserves negative viewBox origin");
        Console.WriteLine("  OK viewBox origin preserved");
        return 0;
    }
}
