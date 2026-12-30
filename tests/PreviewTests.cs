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
        return 0;
    }
}
