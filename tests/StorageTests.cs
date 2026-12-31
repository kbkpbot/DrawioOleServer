using System;
using System.Linq;
using DrawioOleServer;

static class StorageTests
{
    public static int Run()
    {
        var data = new DiagramData {
            Xml = "<mxfile host=\"DrawioOle\"><diagram id=\"d1\"><mxGraphModel/></diagram></mxfile>",
            PreviewPng = new byte[] { 1, 2, 3 },
            PreviewEmf = new byte[] { 4, 5, 6 },
            ExtentHimetric = new Native.SIZE { cx = 10000, cy = 6000 },
            ModifiedUtc = new DateTime(2026, 12, 30, 0, 0, 0, DateTimeKind.Utc)
        };
        byte[] bytes = OleStorage.Serialize(data.Xml, data.PreviewPng, data.PreviewEmf, data.ExtentHimetric, data.ModifiedUtc);
        var back = OleStorage.Deserialize(bytes);
        RunTests.Assert(back.Xml == data.Xml, "Xml roundtrip");
        RunTests.Assert(back.PreviewPng.SequenceEqual(data.PreviewPng), "Png roundtrip");
        RunTests.Assert(back.PreviewEmf.SequenceEqual(data.PreviewEmf), "Emf roundtrip");
        RunTests.Assert(back.ExtentHimetric.cx == 10000 && back.ExtentHimetric.cy == 6000, "Extent roundtrip");
        RunTests.Assert(back.ModifiedUtc == data.ModifiedUtc, "ModifiedUtc roundtrip");
        Console.WriteLine("  OK serialize/deserialize");
        RunTests.Assert(OleStorage.DefaultDiagramXml.Contains("<mxGraphModel"), "DefaultDiagramXml");
        byte[] corrupted = (byte[])bytes.Clone();
        using (var ms = new System.IO.MemoryStream(corrupted))
        using (var bw = new System.IO.BinaryWriter(ms))
        {
            ms.Position = corrupted.Length - 8;
            bw.Write(long.MaxValue);
        }
        bool rejected = false;
        try { OleStorage.Deserialize(corrupted); }
        catch (System.IO.InvalidDataException) { rejected = true; }
        RunTests.Assert(rejected, "Corrupt ModifiedUtc ticks rejected");
        Console.WriteLine("  OK corrupt storage rejected");
        return 0;
    }
}
