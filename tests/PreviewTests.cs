using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using DrawioOleServer;

static class PreviewTests
{
    static int MeasureDarkWidth(Svg.SvgDocument doc, int w, int h)
    {
        using (var bmp = new Bitmap(w, h))
        using (var g = Graphics.FromImage(bmp))
        {
            g.Clear(Color.White);
            doc.Draw(g, new SizeF(w, h));
            int minX = int.MaxValue, maxX = -1;
            for (int y = 0; y < h; y++)
                for (int x = 0; x < w; x++)
                    if (bmp.GetPixel(x, y).R < 128)
                    {
                        if (x < minX) minX = x;
                        if (x > maxX) maxX = x;
                    }
            return maxX >= minX ? maxX - minX + 1 : 0;
        }
    }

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

        // Regression: SVG.NET must resolve draw.io's Romanized CJK font names to the localized
        // GDI+ family, otherwise Chinese bold labels fall back to Microsoft Sans Serif (thin).
        SvgNetPreviewConverter.RegisterLocalizedFonts();
        bool aliasFound = false;
        foreach (var group in Svg.SvgFontManager.LocalizedFamilyNames)
            foreach (var name in group)
                if (string.Equals(name, "Microsoft YaHei", StringComparison.OrdinalIgnoreCase)) aliasFound = true;
        RunTests.Assert(aliasFound, "Microsoft YaHei alias registered");
        string boldSvg = "<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"260\" height=\"60\">" +
            "<text x=\"10\" y=\"25\" fill=\"#333333\" font-family=\"Microsoft YaHei\" font-size=\"15px\" font-weight=\"bold\">\u7CFB\u7EDF\u8BBE\u7F6E</text>" +
            "<text x=\"10\" y=\"50\" fill=\"#333333\" font-family=\"Microsoft YaHei\" font-size=\"15px\">\u7CFB\u7EDF\u8BBE\u7F6E</text></svg>";
        int bw, bh;
        var boldDoc = SvgNetPreviewConverter.PreprocessSvg(boldSvg, out bw, out bh);
        using (var bb = new Bitmap(bw, bh))
        using (var bg = Graphics.FromImage(bb))
        {
            bg.Clear(Color.White);
            boldDoc.Draw(bg, new SizeF(bw, bh));
            int upper = 0, lower = 0;
            for (int y = 5; y < 32; y++) for (int x = 8; x < 100; x++)
                if (bb.GetPixel(x, y).R < 128) upper++;
            for (int y = 32; y < 58; y++) for (int x = 8; x < 100; x++)
                if (bb.GetPixel(x, y).R < 128) lower++;
            RunTests.Assert(upper > lower * 1.15, "Bold CJK label renders heavier (" + upper + " vs " + lower + ")");
        }
        Console.WriteLine("  OK localized CJK font aliases preserve bold weight");

        // Regression: draw.io's default SVG font-family is Helvetica (or Arial,Helvetica).
        // Helvetica is not installed on Windows and previously fell back to Microsoft Sans
        // Serif, while CJK labels under Helvetica/Arial fell back to SimSun and lost bold.
        string[] installedFamilies = FontFamily.Families.Select(f => f.Name).ToArray();
        var installedSet = new HashSet<string>(installedFamilies, StringComparer.OrdinalIgnoreCase);
        if (!installedSet.Contains("Helvetica"))
        {
            bool helveticaMapped = false;
            foreach (var group in Svg.SvgFontManager.LocalizedFamilyNames)
                if (group.Length > 1 && string.Equals(group[0], "Helvetica", StringComparison.OrdinalIgnoreCase))
                    foreach (var name in group.Skip(1))
                        if (installedFamilies.Any(n => string.Equals(n, name, StringComparison.OrdinalIgnoreCase)))
                            helveticaMapped = true;
            RunTests.Assert(helveticaMapped, "Helvetica alias targets an installed font");
        }
        foreach (var group in Svg.SvgFontManager.LocalizedFamilyNames)
        {
            if (group.Length < 2) continue;
            RunTests.Assert(!installedSet.Contains(group[0]),
                "Font alias primary must not shadow an installed family: " + group[0]);
            RunTests.Assert(group.Skip(1).Any(n => installedSet.Contains(n)),
                "Font alias must target an installed family: " + string.Join(",", group));
        }
        string helvBoldSvg = "<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"260\" height=\"60\">" +
            "<text x=\"10\" y=\"25\" fill=\"#333333\" font-family=\"Helvetica\" font-size=\"15px\" font-weight=\"bold\">\u7CFB\u7EDF\u8BBE\u7F6E</text>" +
            "<text x=\"10\" y=\"50\" fill=\"#333333\" font-family=\"Arial,Helvetica\" font-size=\"15px\">\u7CFB\u7EDF\u8BBE\u7F6E</text></svg>";
        int hbw, hbh;
        var helvDoc = SvgNetPreviewConverter.PreprocessSvg(helvBoldSvg, out hbw, out hbh);
        using (var hb = new Bitmap(hbw, hbh))
        using (var hg = Graphics.FromImage(hb))
        {
            hg.Clear(Color.White);
            helvDoc.Draw(hg, new SizeF(hbw, hbh));
            int upper = 0, lower = 0;
            for (int y = 5; y < 32; y++) for (int x = 8; x < 110; x++)
                if (hb.GetPixel(x, y).R < 128) upper++;
            for (int y = 32; y < 58; y++) for (int x = 8; x < 110; x++)
                if (hb.GetPixel(x, y).R < 128) lower++;
            RunTests.Assert(upper > lower * 1.15,
                "Helvetica/Arial CJK text uses CJK family and preserves bold (" + upper + " vs " + lower + ")");
        }
        Console.WriteLine("  OK Helvetica/Arial CJK font mapping avoids fallback");

        // Regression: draw.io rich-text labels encode bold as inline HTML inside
        // <foreignObject>; the sibling <text> fallback carries plain text only.
        // PreprocessSvg must promote HTML bold runs to font-weight/tspans before
        // dropping foreignObject, otherwise rich-text bold disappears in previews.
        string richBoldSvg = "<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"260\" height=\"130\" viewBox=\"0 0 260 130\">" +
            "<switch><foreignObject width=\"100%\" height=\"100%\"><div xmlns=\"http://www.w3.org/1999/xhtml\" style=\"display: flex;\">" +
            "<div style=\"box-sizing: border-box; font-size: 0; text-align: center;\"><div style=\"display: inline-block; font-size: 24px; font-family: 'Microsoft YaHei';\">" +
            "<b>\u7CFB\u7EDF</b></div></div></div></foreignObject>" +
            "<text x=\"10\" y=\"45\" fill=\"#222222\" font-family=\"'Microsoft YaHei'\" font-size=\"24px\">\u7CFB\u7EDF</text></switch>" +
            "<text x=\"10\" y=\"105\" fill=\"#222222\" font-family=\"'Microsoft YaHei'\" font-size=\"24px\">\u7CFB\u7EDF</text></svg>";
        int rw, rh;
        var richDoc = SvgNetPreviewConverter.PreprocessSvg(richBoldSvg, out rw, out rh);
        using (var rb = new Bitmap(rw, rh))
        using (var rg = Graphics.FromImage(rb))
        {
            rg.Clear(Color.White);
            richDoc.Draw(rg, new SizeF(rw, rh));
            int upper = 0, lower = 0;
            for (int y = 10; y < 60; y++) for (int x = 5; x < 120; x++)
                if (rb.GetPixel(x, y).R < 128) upper++;
            for (int y = 70; y < 125; y++) for (int x = 5; x < 120; x++)
                if (rb.GetPixel(x, y).R < 128) lower++;
            RunTests.Assert(upper > lower * 1.15,
                "Rich-text HTML bold is preserved as bold (rich " + upper + " vs plain " + lower + ")");
        }
        string richPartialSvg = "<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"260\" height=\"60\" viewBox=\"0 0 260 60\">" +
            "<switch><foreignObject width=\"100%\" height=\"100%\"><div xmlns=\"http://www.w3.org/1999/xhtml\">" +
            "<div style=\"font-size: 20px; font-family: 'Microsoft YaHei';\">\u8F68<b>\u9053</b>\u4FE1\u53F7</div>" +
            "</div></foreignObject>" +
            "<text x=\"10\" y=\"40\" fill=\"#222222\" font-family=\"'Microsoft YaHei'\" font-size=\"20px\">\u8F68\u9053\u4FE1\u53F7</text></switch></svg>";
        int pw2, ph2;
        var partialDoc = SvgNetPreviewConverter.PreprocessSvg(richPartialSvg, out pw2, out ph2);
        bool boldSpan = false;
        foreach (var el in partialDoc.Descendants())
        {
            var span = el as Svg.SvgTextSpan;
            if (span != null && span.FontWeight == Svg.SvgFontWeight.Bold &&
                span.Content != null && span.Content.IndexOf('\u9053') >= 0)
                boldSpan = true;
        }
        RunTests.Assert(boldSpan, "Rich-text partial bold becomes a bold tspan");

        // Regression: splitting rich-text runs into tspans must preserve surrounding spaces.
        string richSpaceSvg = "<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"300\" height=\"60\" viewBox=\"0 0 300 60\">" +
            "<switch><foreignObject width=\"100%\" height=\"100%\"><div xmlns=\"http://www.w3.org/1999/xhtml\">" +
            "<div style=\"font-size: 24px; font-family: 'Microsoft YaHei';\">Normal <b>Bold</b> Normal</div>" +
            "</div></foreignObject>" +
            "<text x=\"10\" y=\"40\" fill=\"#222222\" font-family=\"'Microsoft YaHei'\" font-size=\"24px\">Normal Bold Normal</text></switch></svg>";
        string plainSpaceSvg = "<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"300\" height=\"60\" viewBox=\"0 0 300 60\">" +
            "<text x=\"10\" y=\"40\" fill=\"#222222\" font-family=\"'Microsoft YaHei'\" font-size=\"24px\">Normal Bold Normal</text></svg>";
        int sw, sh, tw, th;
        var richSpaceDoc = SvgNetPreviewConverter.PreprocessSvg(richSpaceSvg, out sw, out sh);
        var plainSpaceDoc = SvgNetPreviewConverter.PreprocessSvg(plainSpaceSvg, out tw, out th);
        int richW = MeasureDarkWidth(richSpaceDoc, sw, sh);
        int plainW = MeasureDarkWidth(plainSpaceDoc, tw, th);
        RunTests.Assert(richW >= plainW - 1,
            "Rich-text partial bold preserves spaces (rich " + richW + " vs plain " + plainW + ")");
        Console.WriteLine("  OK rich-text HTML bold preserved in SVG preview");

        // Regression: negative viewBox origin must be preserved, not clipped to (0,0)
        string offsetSvg = "<svg xmlns=\"http://www.w3.org/2000/svg\" viewBox=\"-10 -20 100 50\">" +
            "<rect x=\"-10\" y=\"-20\" width=\"100\" height=\"50\" fill=\"#6d6e71\"/></svg>";
        int ow, oh;
        Svg.SvgDocument odoc = SvgNetPreviewConverter.PreprocessSvg(offsetSvg, out ow, out oh);
        RunTests.Assert(Math.Abs(odoc.ViewBox.MinX - (-10)) < 0.01 && Math.Abs(odoc.ViewBox.MinY - (-20)) < 0.01,
            "PreprocessSvg preserves negative viewBox origin");
        Console.WriteLine("  OK viewBox origin preserved");

        // Regression: draw.io 33.x emits adaptive light-dark()/var(--ge-adaptive-fg) inline CSS.
        // Svg.NET/ExCSS ignores those values and renders white fills as black unless normalized.
        string adaptiveSvg = "<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"80\" height=\"40\" viewBox=\"0 0 80 40\">" +
            "<style type=\"text/css\">@supports (color: light-dark(#000, #fff)) { svg { --ge-adaptive-fg: light-dark(#000000, var(--ge-light-color, #ffffff)); } }</style>" +
            "<rect x=\"5\" y=\"5\" width=\"70\" height=\"30\" fill=\"#ffffff\" stroke=\"none\" style=\"fill: light-dark(rgb(255, 255, 255), rgb(45, 45, 45));\"/>" +
            "<path d=\"M 10 20 L 70 20\" fill=\"none\" stroke=\"#000000\" style=\"stroke: var(--ge-adaptive-fg, #000000);\"/></svg>";
        int aw, ah;
        Svg.SvgDocument adaptiveDoc = SvgNetPreviewConverter.PreprocessSvg(adaptiveSvg, out aw, out ah);
        using (var ab = new Bitmap(aw, ah))
        using (Graphics ag = Graphics.FromImage(ab))
        {
            ag.Clear(Color.White);
            adaptiveDoc.Draw(ag, new SizeF(aw, ah));
            Color c = ab.GetPixel(40, 10);
            RunTests.Assert(c.R > 240 && c.G > 240 && c.B > 240,
                "draw.io 33.x light-dark fill resolves to light color (got " + c + ")");
        }
        Console.WriteLine("  OK draw.io 33.x adaptive light-dark colors");

        // Regression: under DPI scaling the hidden preview WebView2 can start at view.scale=0.01,
        // making draw.io's SVG export drop thin (strokeWidth=1.5), curved and dashed edges.
        // EmbedBridge.ExportSvg resets the preview view scale to 1 before exporting.
        string thinXml = "<mxfile><diagram><mxGraphModel><root><mxCell id=\"0\"/><mxCell id=\"1\" parent=\"0\"/>" +
            "<mxCell id=\"2\" value=\"\" style=\"endArrow=none;startArrow=none;html=1;strokeWidth=1.5;\" edge=\"1\" parent=\"1\">" +
            "<mxGeometry relative=\"1\" as=\"geometry\"><mxPoint x=\"20\" y=\"20\" as=\"sourcePoint\"/>" +
            "<mxPoint x=\"120\" y=\"20\" as=\"targetPoint\"/></mxGeometry></mxCell></root></mxGraphModel></diagram></mxfile>";
        string thinSvg = PreviewRenderer.RenderSvg(thinXml, 20000);
        RunTests.Assert(!string.IsNullOrEmpty(thinSvg) && thinSvg.Contains("stroke-width=\"1.5\""),
            "PreviewRenderer preserves thin edges at DPI scaling");
        Console.WriteLine("  OK preview export preserves thin/curved/dashed edges");
        return 0;
    }
}
