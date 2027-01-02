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
