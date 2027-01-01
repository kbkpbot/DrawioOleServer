using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using DrawioOleServer;

// Pure-logic boundary tests: serialization limits, malformed diagram inputs,
// canvas math, language mapping, offline URL whitelist and enumerator edges.
static class BoundaryTests
{
    static void AssertThrows<T>(Action action, string message) where T : Exception
    {
        try { action(); }
        catch (T) { return; }
        catch (Exception ex)
        {
            throw new Exception("ASSERT: " + message + " (unexpected " + ex.GetType().Name + ": " + ex.Message + ")");
        }
        throw new Exception("ASSERT: " + message + " (no exception thrown)");
    }

    static byte[] DeflateRaw(byte[] data)
    {
        using (var ms = new MemoryStream())
        {
            using (var ds = new DeflateStream(ms, CompressionLevel.Optimal, true))
                ds.Write(data, 0, data.Length);
            return ms.ToArray();
        }
    }

    static byte[] BigEndian32(int value)
    {
        return new byte[] { (byte)(value >> 24), (byte)(value >> 16), (byte)(value >> 8), (byte)value };
    }

    static byte[] PngChunk(string type, byte[] data)
    {
        using (var ms = new MemoryStream())
        {
            byte[] t = Encoding.ASCII.GetBytes(type);
            ms.Write(BigEndian32(data.Length), 0, 4);
            ms.Write(t, 0, t.Length);
            ms.Write(data, 0, data.Length);
            ms.Write(new byte[4], 0, 4); // CRC placeholder, reader does not verify it
            return ms.ToArray();
        }
    }

    static void WritePng(string path, params byte[][] chunks)
    {
        using (var fs = File.Create(path))
        {
            byte[] sig = { 137, 80, 78, 71, 13, 10, 26, 10 };
            fs.Write(sig, 0, sig.Length);
            foreach (byte[] c in chunks) fs.Write(c, 0, c.Length);
        }
    }

    static byte[] BuildStorageBlob(uint flags, byte[] xmlPayload, int pngLen, byte[] pngBytes,
        int emfLen, byte[] emfBytes, long ticks)
    {
        using (var ms = new MemoryStream())
        using (var bw = new BinaryWriter(ms))
        {
            bw.Write(Encoding.ASCII.GetBytes("DIOLE001"));
            bw.Write(flags);
            bw.Write(xmlPayload.Length);
            bw.Write(xmlPayload);
            bw.Write(pngLen);
            if (pngBytes != null) bw.Write(pngBytes);
            bw.Write(emfLen);
            if (emfBytes != null) bw.Write(emfBytes);
            bw.Write(0); bw.Write(0); // extent cx, cy
            bw.Write(ticks);
            bw.Flush();
            return ms.ToArray();
        }
    }

    static byte[] PatchInt32(byte[] src, int offset, int value)
    {
        byte[] copy = (byte[])src.Clone();
        byte[] v = BitConverter.GetBytes(value);
        Array.Copy(v, 0, copy, offset, 4);
        return copy;
    }

    public static int Run()
    {
        TestStorage();
        TestStorageStreams();
        TestDiagramReader();
        TestCanvas();
        TestLanguage();
        TestOffline();
        TestEnumerators();
        Console.WriteLine("  OK boundary suites");
        return 0;
    }

    static void TestStorage()
    {
        string xml = "<mxfile host=\"DrawioOle\"><diagram id=\"d1\"><mxGraphModel/></diagram></mxfile>";
        DateTime utc = new DateTime(2026, 12, 31, 12, 34, 56, DateTimeKind.Utc);
        byte[] png = { 1, 2, 3, 4 };
        byte[] emf = { 9, 8, 7 };
        var size = new Native.SIZE { cx = 12345, cy = 6789 };
        byte[] bytes = OleStorage.Serialize(xml, png, emf, size, utc);
        DiagramData back = OleStorage.Deserialize(bytes);
        RunTests.Assert(back.Xml == xml && back.PreviewPng.SequenceEqual(png) && back.PreviewEmf.SequenceEqual(emf),
            "small XML roundtrip");
        RunTests.Assert(back.ExtentHimetric.cx == 12345 && back.ExtentHimetric.cy == 6789 && back.ModifiedUtc == utc,
            "extent/ModifiedUtc roundtrip");

        // Large repetitive XML takes the deflate path (flags == 1).
        var big = new StringBuilder();
        big.Append("<mxfile><diagram id=\"d1\"><mxGraphModel><root>");
        for (int i = 0; i < 400; i++) big.Append("<mxCell id=\"c" + i + "\" value=\"Repeated label\"/>");
        big.Append("</root></mxGraphModel></diagram></mxfile>");
        string bigXml = big.ToString();
        byte[] bigBytes = OleStorage.Serialize(bigXml, null, null, size, utc);
        RunTests.Assert(BitConverter.ToUInt32(bigBytes, 8) == 1, "large XML uses deflate flag");
        DiagramData bigBack = OleStorage.Deserialize(bigBytes);
        RunTests.Assert(bigBack.Xml == bigXml && bigBack.PreviewPng.Length == 0 && bigBack.PreviewEmf.Length == 0,
            "deflated XML roundtrip with null previews");

        string cjk = "<mxfile><diagram>\u56FE\u5F62\u6807\u7B7E</diagram></mxfile>";
        RunTests.Assert(OleStorage.Deserialize(OleStorage.Serialize(cjk, null, null, size, utc)).Xml == cjk,
            "UTF-8 roundtrip");

        DiagramData empty = OleStorage.Deserialize(OleStorage.Serialize(null, null, null, new Native.SIZE(), DateTime.UtcNow));
        RunTests.Assert(empty.Xml == "" && empty.PreviewPng.Length == 0 && empty.PreviewEmf.Length == 0,
            "null XML serialized as empty");

        AssertThrows<InvalidDataException>(() => OleStorage.Deserialize(null), "null payload rejected");
        AssertThrows<InvalidDataException>(() => OleStorage.Deserialize(new byte[0]), "empty payload rejected");
        AssertThrows<InvalidDataException>(() => OleStorage.Deserialize(new byte[15]), "short payload rejected");
        byte[] wrongHeader = (byte[])bytes.Clone();
        wrongHeader[0] = (byte)'X';
        AssertThrows<InvalidDataException>(() => OleStorage.Deserialize(wrongHeader), "wrong header rejected");
        AssertThrows<InvalidDataException>(() => OleStorage.Deserialize(PatchInt32(bytes, 12, -1)), "negative XML length rejected");
        AssertThrows<InvalidDataException>(() => OleStorage.Deserialize(PatchInt32(bytes, 12, bytes.Length + 1)),
            "oversized XML length rejected");

        long goodTicks = utc.ToUniversalTime().Ticks;
        AssertThrows<InvalidDataException>(() =>
            OleStorage.Deserialize(BuildStorageBlob(0, new byte[0], -1, null, 0, null, goodTicks)),
            "negative PNG length rejected");
        AssertThrows<InvalidDataException>(() =>
            OleStorage.Deserialize(BuildStorageBlob(0, new byte[0], 0, null, -1, null, goodTicks)),
            "negative EMF length rejected");
        AssertThrows<InvalidDataException>(() =>
            OleStorage.Deserialize(BuildStorageBlob(0, new byte[0], 0, null, 0, null, -1)),
            "negative ModifiedUtc ticks rejected");
        AssertThrows<InvalidDataException>(() =>
            OleStorage.Deserialize(BuildStorageBlob(0, new byte[0], 0, null, 0, null, long.MaxValue)),
            "overflow ModifiedUtc ticks rejected");
        AssertThrows<InvalidDataException>(() =>
            OleStorage.Deserialize(BuildStorageBlob(1, new byte[] { 0xFF, 0xFF, 0xFF, 0xFF }, 0, null, 0, null, goodTicks)),
            "corrupt deflate stream rejected");

        // Compressed draw.io diagram payload unwrapping.
        string inner = "<mxGraphModel dx=\"800\"><root><mxCell id=\"0\"/></root></mxGraphModel>";
        string compressed = Convert.ToBase64String(DeflateRaw(Encoding.UTF8.GetBytes(inner)));
        string wrapped = "<mxfile host=\"x\"><diagram id=\"d1\">" + compressed + "</diagram></mxfile>";
        RunTests.Assert(OleStorage.UnwrapDiagramXml(wrapped) == inner, "compressed diagram unwrapped");
        string rawWrapped = "<mxfile><diagram id=\"d1\"><mxGraphModel/></diagram></mxfile>";
        RunTests.Assert(OleStorage.UnwrapDiagramXml(rawWrapped) == rawWrapped, "inline XML diagram left untouched");
        RunTests.Assert(OleStorage.UnwrapDiagramXml(null) == null, "null XML passthrough");
        RunTests.Assert(OleStorage.UnwrapDiagramXml("plain") == "plain", "non-diagram passthrough");
        string badB64 = "<mxfile><diagram id=\"d1\">!!!not-base64!!!</diagram></mxfile>";
        RunTests.Assert(OleStorage.UnwrapDiagramXml(badB64) == badB64, "malformed compressed diagram passthrough");
        Console.WriteLine("  OK storage boundaries");
    }

    static void TestStorageStreams()
    {
        byte[] png = { 1, 2, 3 };
        byte[] emf = { 4, 5, 6 };
        var input = new DiagramData
        {
            Xml = "<mxfile>\u6D4B\u8BD5</mxfile>",
            PreviewPng = png,
            PreviewEmf = emf,
            ExtentHimetric = new Native.SIZE { cx = 12000, cy = 7000 },
            ModifiedUtc = new DateTime(2026, 1, 1, 0, 0, 0, DateTimeKind.Utc)
        };
        AssertThrows<ArgumentNullException>(() => OleStorage.SaveTo(null, input), "SaveTo null storage");
        AssertThrows<ArgumentNullException>(() => OleStorage.LoadFrom(null), "LoadFrom null storage");
        string path = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "boundary-ole.bin");
        try
        {
            IStorage stg;
            Native.StgCreateDocfile(path, 0x1000 | 0x2 | 0x10, 0, out stg);
            try
            {
                DiagramData defaults = OleStorage.LoadFrom(stg);
                RunTests.Assert(defaults.Xml == OleStorage.DefaultDiagramXml, "empty storage falls back to default XML");
                RunTests.Assert(defaults.ExtentHimetric.cx == 10000 && defaults.ExtentHimetric.cy == 6000,
                    "empty storage default extent");
                RunTests.Assert(defaults.PreviewPng.Length == 0 && defaults.PreviewEmf.Length == 0,
                    "empty storage empty previews");

                OleStorage.SaveTo(stg, input);
                DiagramData back = OleStorage.LoadFrom(stg);
                RunTests.Assert(back.Xml == input.Xml && back.PreviewPng.SequenceEqual(png) && back.PreviewEmf.SequenceEqual(emf),
                    "IStorage roundtrip content");
                RunTests.Assert(back.ExtentHimetric.cx == 12000 && back.ExtentHimetric.cy == 7000 &&
                    back.ModifiedUtc == input.ModifiedUtc, "IStorage roundtrip metadata");

                OleStorage.SaveTo(stg, new DiagramData
                {
                    Xml = null, PreviewPng = null, PreviewEmf = null,
                    ExtentHimetric = new Native.SIZE(), ModifiedUtc = input.ModifiedUtc
                });
                DiagramData nullBack = OleStorage.LoadFrom(stg);
                RunTests.Assert(nullBack.Xml == "" && nullBack.PreviewPng.Length == 0 && nullBack.PreviewEmf.Length == 0,
                    "null fields survive IStorage roundtrip");
            }
            finally { Marshal.ReleaseComObject(stg); }
        }
        finally { try { File.Delete(path); } catch { } }
        Console.WriteLine("  OK IStorage boundaries");
    }

    static void TestDiagramReader()
    {
        string dir = AppDomain.CurrentDomain.BaseDirectory;
        AssertThrows<FileNotFoundException>(() => FileDiagramReader.ReadDiagram(null), "null path rejected");
        AssertThrows<FileNotFoundException>(() => FileDiagramReader.ReadDiagram(""), "empty path rejected");
        AssertThrows<FileNotFoundException>(() => FileDiagramReader.ReadDiagram(Path.Combine(dir, "boundary-missing.drawio")),
            "missing file rejected");

        string txt = Path.Combine(dir, "boundary-unsupported.txt");
        File.WriteAllText(txt, "hello");
        AssertThrows<ArgumentException>(() => FileDiagramReader.ReadDiagram(txt), "unsupported extension rejected");

        string bad = Path.Combine(dir, "boundary-not-diagram.drawio");
        File.WriteAllText(bad, "this is not a diagram");
        AssertThrows<InvalidDataException>(() => FileDiagramReader.ReadDiagram(bad), "non-diagram .drawio rejected");

        string xmlPath = Path.Combine(dir, "boundary-ok.xml");
        File.WriteAllText(xmlPath, "<mxfile/>");
        RunTests.Assert(FileDiagramReader.ReadDiagram(xmlPath) == "<mxfile/>", ".xml extension accepted");

        string mxPath = Path.Combine(dir, "boundary-ok.MXFILE");
        File.WriteAllText(mxPath, "<mxGraphModel/>");
        RunTests.Assert(FileDiagramReader.ReadDiagram(mxPath) == "<mxGraphModel/>",
            ".MXFILE extension accepted case-insensitively");

        string cjkPath = Path.Combine(dir, "boundary-cjk.drawio");
        string cjk = "<mxfile><diagram>\u56FE\u5F62</diagram></mxfile>";
        File.WriteAllText(cjkPath, cjk, new UTF8Encoding(false));
        RunTests.Assert(FileDiagramReader.ReadDiagram(cjkPath) == cjk, ".drawio UTF-8 roundtrip");

        AssertThrows<InvalidDataException>(() => FileDiagramReader.DecodeDrawioText(null), "null drawio text rejected");
        AssertThrows<InvalidDataException>(() => FileDiagramReader.DecodeDrawioText(""), "empty drawio text rejected");
        RunTests.Assert(FileDiagramReader.DecodeDrawioText("<mxfile/>") == "<mxfile/>", "raw drawio text passthrough");
        RunTests.Assert(FileDiagramReader.DecodeDrawioText("%3Cmxfile%2F%3E") == "<mxfile/>", "percent-decoded drawio text");
        string inner = "<mxGraphModel><root/></mxGraphModel>";
        string encoded = Convert.ToBase64String(DeflateRaw(Encoding.UTF8.GetBytes(inner)));
        RunTests.Assert(FileDiagramReader.DecodeDrawioText(encoded) == inner, "base64+deflate drawio text");
        RunTests.Assert(FileDiagramReader.DecodeDrawioText("!!!not-base64!!!") == "!!!not-base64!!!",
            "non-base64 text returns unescaped input");

        string tiny = Path.Combine(dir, "boundary-tiny.png");
        File.WriteAllBytes(tiny, new byte[] { 1, 2, 3 });
        AssertThrows<InvalidDataException>(() => FileDiagramReader.ReadDiagram(tiny), "tiny PNG rejected");

        string noChunk = Path.Combine(dir, "boundary-nochunk.png");
        WritePng(noChunk, PngChunk("IEND", new byte[0]));
        AssertThrows<InvalidDataException>(() => FileDiagramReader.ReadDiagram(noChunk), "PNG without drawio chunk rejected");

        string commentOnly = Path.Combine(dir, "boundary-comment.png");
        WritePng(commentOnly, PngChunk("tEXt", Encoding.ASCII.GetBytes("Comment\0hello")), PngChunk("IEND", new byte[0]));
        AssertThrows<InvalidDataException>(() => FileDiagramReader.ReadDiagram(commentOnly),
            "PNG with unrelated tEXt rejected");

        string textPng = Path.Combine(dir, "boundary-text.png");
        WritePng(textPng, PngChunk("tEXt", Encoding.ASCII.GetBytes("drawio\0<mxfile/>")), PngChunk("IEND", new byte[0]));
        RunTests.Assert(FileDiagramReader.ReadDiagram(textPng) == "<mxfile/>", "PNG tEXt drawio payload decoded");

        string zPng = Path.Combine(dir, "boundary-ztxt.png");
        string zXml = "<mxfile><diagram>ztxt</diagram></mxfile>";
        byte[] rawDeflated = DeflateRaw(Encoding.UTF8.GetBytes(zXml));
        byte[] zPayload = new byte[7 + 1 + 2 + rawDeflated.Length];
        Array.Copy(Encoding.ASCII.GetBytes("drawio\0"), 0, zPayload, 0, 7);
        zPayload[7] = 0;
        zPayload[8] = 0x78; zPayload[9] = 0x9C;
        Array.Copy(rawDeflated, 0, zPayload, 10, rawDeflated.Length);
        WritePng(zPng, PngChunk("zTXt", zPayload), PngChunk("IEND", new byte[0]));
        RunTests.Assert(FileDiagramReader.ReadDiagram(zPng) == zXml, "PNG zTXt drawio payload decoded");
        Console.WriteLine("  OK diagram reader boundaries");
    }

    static void TestCanvas()
    {
        Native.SIZE d = EditorCanvas.DefaultExtent;
        double[][] invalid =
        {
            new double[] { 0, 100 }, new double[] { -5, 100 }, new double[] { 100, 0 }, new double[] { 100, -1 },
            new double[] { double.NaN, 100 }, new double[] { 100, double.NaN },
            new double[] { double.PositiveInfinity, 100 }, new double[] { 100, double.NegativeInfinity }
        };
        foreach (double[] pair in invalid)
        {
            Native.SIZE r = EditorCanvas.ExtentFromBoundsPx(pair[0], pair[1]);
            RunTests.Assert(r.cx == d.cx && r.cy == d.cy, "invalid bounds fall back to default for " + pair[0] + "x" + pair[1]);
        }
        Native.SIZE exact = EditorCanvas.ExtentFromBoundsPx(100, 50);
        RunTests.Assert(exact.cx == 3069 && exact.cy == EditorCanvas.MinHimetric,
            "extent scaling clamps short axis to minimum: " + exact.cx + "x" + exact.cy);
        Native.SIZE regular = EditorCanvas.ExtentFromBoundsPx(200, 150);
        RunTests.Assert(regular.cx == 5715 && regular.cy == 4392,
            "extent scaling within range: " + regular.cx + "x" + regular.cy);
        Native.SIZE tiny = EditorCanvas.ExtentFromBoundsPx(1, 1);
        RunTests.Assert(tiny.cx == EditorCanvas.MinHimetric && tiny.cy == EditorCanvas.MinHimetric,
            "tiny bounds clamp to minimum");
        Native.SIZE huge = EditorCanvas.ExtentFromBoundsPx(2000, 2000);
        RunTests.Assert(huge.cx == EditorCanvas.MaxHimetric && huge.cy == EditorCanvas.MaxHimetric,
            "huge bounds clamp to maximum");
        Native.SIZE mixed = EditorCanvas.ExtentFromBoundsPx(10000, 10);
        RunTests.Assert(mixed.cx == EditorCanvas.MaxHimetric && mixed.cy == EditorCanvas.MinHimetric,
            "per-axis clamping");

        Native.RECT box = new Native.RECT { left = 0, top = 0, right = 100, bottom = 500 };
        Native.RECT tall = EditorCanvas.FitInside(box, 100, 200);
        RunTests.Assert(tall.left == 0 && tall.top == 150 && tall.right == 100 && tall.bottom == 350,
            "tall content centered vertically");
        Native.RECT wideBox = new Native.RECT { left = 0, top = 0, right = 500, bottom = 100 };
        Native.RECT wide = EditorCanvas.FitInside(wideBox, 200, 50);
        RunTests.Assert(wide.left == 50 && wide.top == 0 && wide.right == 450 && wide.bottom == 100,
            "wide content centered horizontally");
        Native.RECT offset = new Native.RECT { left = -100, top = -50, right = 100, bottom = 50 };
        Native.RECT centered = EditorCanvas.FitInside(offset, 100, 100);
        RunTests.Assert(centered.left == -50 && centered.top == -50 && centered.right == 50 && centered.bottom == 50,
            "negative-origin box honored");
        Native.RECT square = new Native.RECT { left = 0, top = 0, right = 100, bottom = 100 };
        Native.RECT halfWide = EditorCanvas.FitInside(square, 200, 50);
        RunTests.Assert(halfWide.left == 0 && halfWide.top == 37 && halfWide.right == 100 && halfWide.bottom == 62,
            "letterbox rounding inside box");
        Native.RECT same = EditorCanvas.FitInside(box, 0, 200);
        RunTests.Assert(same.left == box.left && same.top == box.top && same.right == box.right && same.bottom == box.bottom,
            "zero content size returns box unchanged");
        Native.RECT neg = EditorCanvas.FitInside(box, -10, 100);
        RunTests.Assert(neg.left == box.left && neg.top == box.top && neg.right == box.right && neg.bottom == box.bottom,
            "negative content size returns box unchanged");
        Native.RECT fromZero = EditorCanvas.FitInside(new Native.RECT(), 100, 50);
        RunTests.Assert(fromZero.right - fromZero.left >= 1 && fromZero.bottom - fromZero.top >= 1,
            "zero-size box yields at least 1x1");
        Console.WriteLine("  OK canvas boundaries");
    }

    static void TestLanguage()
    {
        RunTests.Assert(EditorLanguage.Resolve(null) == "en", "null culture -> en");
        RunTests.Assert(EditorLanguage.Resolve("   ") == "en", "blank culture -> en");
        RunTests.Assert(EditorLanguage.Resolve("zh_CN") == "zh", "underscore zh_CN -> zh");
        RunTests.Assert(EditorLanguage.Resolve("ZH-hk") == "zh-tw", "case-insensitive zh-HK -> zh-tw");
        RunTests.Assert(EditorLanguage.Resolve("zh-Hans") == "zh", "zh-Hans -> zh");
        RunTests.Assert(EditorLanguage.Resolve("zh-Hant-CN") == "zh-tw", "zh-Hant remote -> zh-tw");
        RunTests.Assert(EditorLanguage.Resolve("zh-MO") == "zh-tw", "zh-MO -> zh-tw");
        RunTests.Assert(EditorLanguage.Resolve("PT-br") == "pt-br", "PT-br -> pt-br");
        RunTests.Assert(EditorLanguage.Resolve("pt-PT") == "pt", "pt-PT -> pt");
        RunTests.Assert(EditorLanguage.Resolve("nb-NO") == "no", "nb-NO -> no");
        RunTests.Assert(EditorLanguage.Resolve("nn-NO") == "no", "nn-NO -> no");
        RunTests.Assert(EditorLanguage.Resolve("  de-DE  ") == "de", "trimmed culture -> primary tag");
        RunTests.Assert(EditorLanguage.Resolve("fil-PH") == "fil", "fil-PH -> fil");
        RunTests.Assert(EditorLanguage.Resolve("fa") == "fa", "fa supported");
        RunTests.Assert(EditorLanguage.Resolve("sk-SK") == "en", "unsupported language falls back to en");
        RunTests.Assert(EditorLanguage.Resolve("sr-Latn") == "sr", "script suffix falls back to primary");
        RunTests.Assert(EditorLanguage.ClosePrompt(null) == EditorLanguage.ClosePrompt("en-US"), "null prompt culture -> en");
        RunTests.Assert(EditorLanguage.ClosePrompt("zh-HK") == EditorLanguage.ClosePrompt("zh-TW"), "zh-HK prompt matches zh-TW");
        RunTests.Assert(EditorLanguage.ClosePrompt("nb-NO") == EditorLanguage.ClosePrompt("no"), "nb-NO prompt matches no");
        RunTests.Assert(EditorLanguage.ClosePrompt("fr").StartsWith("Le diagramme"), "fr prompt localized");
        RunTests.Assert(EditorLanguage.ClosePrompt("ko").Length > 0 &&
            EditorLanguage.ClosePrompt("ko") != EditorLanguage.ClosePrompt("en"), "ko prompt localized");
        Console.WriteLine("  OK language boundaries");
    }

    static void TestOffline()
    {
        RunTests.Assert(OfflineWebView.IsAllowed("http://drawio.ole.local/index.html"), "http virtual host allowed");
        RunTests.Assert(OfflineWebView.IsAllowed("HTTPS://DRAWIO.OLE.LOCAL/editor"), "uppercase https virtual host allowed");
        RunTests.Assert(OfflineWebView.IsAllowed("data:image/png;base64,AAAA"), "data URI allowed");
        RunTests.Assert(OfflineWebView.IsAllowed("blob:http://drawio.ole.local/abc"), "blob URI allowed");
        RunTests.Assert(OfflineWebView.IsAllowed("about:blank"), "about: allowed");
        RunTests.Assert(OfflineWebView.IsAllowed("edge://settings"), "edge:// allowed");
        RunTests.Assert(!OfflineWebView.IsAllowed(null), "null URI blocked");
        RunTests.Assert(!OfflineWebView.IsAllowed(""), "empty URI blocked");
        RunTests.Assert(!OfflineWebView.IsAllowed("https://fonts.googleapis.com/css"), "external font blocked");
        RunTests.Assert(!OfflineWebView.IsAllowed("http://drawio.ole.local.evil.com/"), "lookalike host blocked");
        RunTests.Assert(!OfflineWebView.IsAllowed("http://drawio.ole.local@evil.com/"), "userinfo trick blocked");
        RunTests.Assert(!OfflineWebView.IsAllowed("file:///C:/Windows/win.ini"), "file URI blocked");
        RunTests.Assert(!OfflineWebView.IsAllowed("ftp://drawio.ole.local/x"), "ftp virtual host blocked");
        RunTests.Assert(!OfflineWebView.IsAllowed("javascript:alert(1)"), "javascript URI blocked");
        RunTests.Assert(!OfflineWebView.IsAllowed("drawio.ole.local/index.html"), "scheme-less host blocked");
        Console.WriteLine("  OK offline whitelist boundaries");
    }

    static void TestEnumerators()
    {
        var fmt = new EnumFormatEtcImpl();
        IntPtr buf = Marshal.AllocHGlobal(8 * Marshal.SizeOf(typeof(Native.FORMATETC)));
        IntPtr cnt = Marshal.AllocHGlobal(4);
        try
        {
            RunTests.Assert(fmt.Skip(0) == Native.S_OK, "Skip(0) is a no-op");
            RunTests.Assert(fmt.Skip(2) == Native.S_OK, "Skip(2) inside range");
            RunTests.Assert(fmt.Next(2, buf, cnt) == Native.S_OK && Marshal.ReadInt32(cnt) == 2, "Next(2) after Skip(2)");
            int sz = Marshal.SizeOf(typeof(Native.FORMATETC));
            for (int i = 0; i < 2; i++)
            {
                Native.FORMATETC item = (Native.FORMATETC)Marshal.PtrToStructure(
                    new IntPtr(buf.ToInt64() + i * sz), typeof(Native.FORMATETC));
                RunTests.Assert(item.lindex == -1 && item.dwAspect == Native.DVASPECT_CONTENT,
                    "enumerated FORMATETC canonical flags");
                RunTests.Assert(item.cfFormat == Native.CF_UNICODETEXT ||
                    item.cfFormat == DrawioOleObject.EmbeddedClipboardFormat, "enumerated FORMATETC order after Skip(2)");
            }
            RunTests.Assert(fmt.Next(2, buf, cnt) == Native.S_FALSE && Marshal.ReadInt32(cnt) == 1,
                "Next past end returns partial S_FALSE");
            RunTests.Assert(fmt.Next(1, buf, cnt) == Native.S_FALSE && Marshal.ReadInt32(cnt) == 0,
                "Next at end returns S_FALSE with 0");
            RunTests.Assert(fmt.Next(0, buf, cnt) == Native.S_OK && Marshal.ReadInt32(cnt) == 0, "Next(0) is a no-op");
            RunTests.Assert(fmt.Skip(1) == Native.S_FALSE, "Skip past end returns S_FALSE");
            RunTests.Assert(fmt.Skip(uint.MaxValue) == Native.S_FALSE, "huge Skip does not overflow");
            RunTests.Assert(fmt.Next(1, buf, cnt) == Native.S_FALSE && Marshal.ReadInt32(cnt) == 0,
                "Next after huge Skip is empty");

            RunTests.Assert(fmt.Reset() == Native.S_OK, "Reset");
            IEnumFORMATETC clone;
            RunTests.Assert(fmt.Next(1, buf, IntPtr.Zero) == Native.S_OK, "Next(1) tolerates NULL pceltFetched");
            RunTests.Assert(fmt.Clone(out clone) == Native.S_OK && clone != null, "Clone");
            RunTests.Assert(clone.Skip(1) == Native.S_OK, "clone advances independently");
            RunTests.Assert(fmt.Next(1, buf, cnt) == Native.S_OK && Marshal.ReadInt32(cnt) == 1,
                "original index unaffected by clone");
            Native.FORMATETC second = (Native.FORMATETC)Marshal.PtrToStructure(buf, typeof(Native.FORMATETC));
            RunTests.Assert(second.cfFormat == Native.CF_METAFILEPICT, "original enumerator continues at METAFILEPICT");
            RunTests.Assert(fmt.Reset() == Native.S_OK && fmt.Next(8, buf, cnt) == Native.S_FALSE &&
                Marshal.ReadInt32(cnt) == 5, "enumerates exactly five formats then S_FALSE");
            RunTests.Assert(fmt.Next(1, IntPtr.Zero, cnt) == Native.E_POINTER,
                "FORMATETC Next rejects NULL rgelt");
            RunTests.Assert(fmt.Next(2, buf, IntPtr.Zero) == Native.E_INVALIDARG,
                "FORMATETC Next rejects NULL pceltFetched when celt > 1");

            var verb = new EnumOleVerbImpl();
            RunTests.Assert(verb.Skip(uint.MaxValue) == Native.S_FALSE, "verb huge Skip does not overflow");
            RunTests.Assert(verb.Reset() == Native.S_OK, "verb Reset after clamp");
            int vsz = Marshal.SizeOf(typeof(Native.OLEVERB));
            IntPtr vbuf = Marshal.AllocHGlobal(3 * vsz);
            try
            {
                RunTests.Assert(verb.Next(3, vbuf, cnt) == Native.S_FALSE && Marshal.ReadInt32(cnt) == 2,
                    "two verbs enumerated");
                RunTests.Assert(Marshal.ReadInt32(vbuf) == Native.OLEIVERB_PRIMARY, "first verb is primary");
                RunTests.Assert(Marshal.ReadInt32(new IntPtr(vbuf.ToInt64() + vsz)) == Native.OLEIVERB_OPEN,
                    "second verb is open");
                RunTests.Assert(verb.Reset() == Native.S_OK, "verb Reset");
                RunTests.Assert(verb.Skip(1) == Native.S_OK, "verb Skip(1) from start");
                RunTests.Assert(verb.Skip(1) == Native.S_OK, "verb Skip to exact end is S_OK");
                RunTests.Assert(verb.Skip(1) == Native.S_FALSE, "verb Skip past end is S_FALSE");
                RunTests.Assert(verb.Next(1, vbuf, IntPtr.Zero) == Native.S_FALSE, "verb Next at end is S_FALSE");
                RunTests.Assert(verb.Reset() == Native.S_OK && verb.Next(1, vbuf, IntPtr.Zero) == Native.S_OK,
                    "verb Next(1) tolerates NULL pceltFetched");
                RunTests.Assert(verb.Next(1, IntPtr.Zero, cnt) == Native.E_POINTER,
                    "verb Next rejects NULL rgelt");
                RunTests.Assert(verb.Next(2, vbuf, IntPtr.Zero) == Native.E_INVALIDARG,
                    "verb Next rejects NULL pceltFetched when celt > 1");
            }
            finally { Marshal.FreeHGlobal(vbuf); }
        }
        finally
        {
            Marshal.FreeHGlobal(buf);
            Marshal.FreeHGlobal(cnt);
        }
        Console.WriteLine("  OK enumerator boundaries");
    }
}
