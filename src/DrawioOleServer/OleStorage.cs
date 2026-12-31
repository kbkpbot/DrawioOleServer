using System;
using System.IO;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Text;
using System.Linq;
using System.Xml.Linq;

namespace DrawioOleServer
{
    public sealed class DiagramData
    {
        public string Xml;
        public byte[] PreviewPng;
        public byte[] PreviewEmf;
        public Native.SIZE ExtentHimetric;
        public DateTime ModifiedUtc;
    }

    public static class OleStorage
    {
        public const string Header = "DIOLE001";
        private const uint STGM_CREATE = 0x00001000;
        private const uint STGM_READWRITE = 0x00000002;
        private const uint STGM_SHARE_EXCLUSIVE = 0x00000010;
        private const uint STREAM_SEEK_SET = 0;
        private const uint STREAM_SEEK_END = 2;

        public static string DefaultDiagramXml =
            "<mxfile host=\"DrawioOle\"><diagram id=\"d1\" name=\"Page-1\">" +
            "<mxGraphModel dx=\"800\" dy=\"500\" grid=\"1\" gridSize=\"10\" guides=\"1\" " +
            "tooltips=\"1\" connect=\"1\" arrows=\"1\" fold=\"1\" page=\"1\" pageScale=\"1\" " +
            "pageWidth=\"850\" pageHeight=\"1100\" math=\"0\" shadow=\"0\">" +
            "<root><mxCell id=\"0\"/><mxCell id=\"1\" parent=\"0\"/>" +
            "<mxCell id=\"2\" value=\"Hello draw.io OLE\" " +
            "style=\"rounded=1;whiteSpace=wrap;html=1;fillColor=#dae8fc;strokeColor=#6c8ebf;\" " +
            "vertex=\"1\" parent=\"1\"><mxGeometry x=\"120\" y=\"100\" width=\"180\" height=\"60\" as=\"geometry\"/>" +
            "</mxCell></root></mxGraphModel></diagram></mxfile>";

        public static string DefaultDiagramSvg =
            "<svg xmlns=\"http://www.w3.org/2000/svg\" xmlns:xlink=\"http://www.w3.org/1999/xlink\" " +
            "version=\"1.1\" width=\"181px\" height=\"61px\" viewBox=\"-0.5 -0.5 181 61\">" +
            "<g><rect x=\"0\" y=\"0\" width=\"180\" height=\"60\" rx=\"9\" ry=\"9\" " +
            "fill=\"#dae8fc\" stroke=\"#6c8ebf\"/>" +
            "<text x=\"90\" y=\"34\" fill=\"#000000\" font-family=\"Helvetica\" " +
            "font-size=\"12px\" text-anchor=\"middle\">Hello draw.io OLE</text></g></svg>";

        public static string UnwrapDiagramXml(string xml)
        {
            if (string.IsNullOrEmpty(xml) || !xml.Contains("<diagram")) return xml;
            try
            {
                var doc = XDocument.Parse(xml);
                var diag = doc.Descendants().FirstOrDefault(e => e.Name.LocalName == "diagram");
                if (diag == null || string.IsNullOrWhiteSpace(diag.Value)) return xml;
                string val = diag.Value.Trim();
                if (val[0] == '<') return xml;
                byte[] compressed = Convert.FromBase64String(val);
                using (var ms = new MemoryStream(compressed))
                using (var ds = new DeflateStream(ms, CompressionMode.Decompress))
                using (var outMs = new MemoryStream())
                {
                    ds.CopyTo(outMs);
                    string inner = Encoding.UTF8.GetString(outMs.ToArray());
                    if (inner.Contains("<mxGraphModel")) return inner;
                }
            }
            catch { }
            return xml;
        }

        public static byte[] Serialize(string diagramXml, byte[] previewPng, byte[] previewEmf, Native.SIZE extentHimetric)
        {
            return Serialize(diagramXml, previewPng, previewEmf, extentHimetric, DateTime.UtcNow);
        }

        public static byte[] Serialize(string diagramXml, byte[] previewPng, byte[] previewEmf, Native.SIZE extentHimetric, DateTime modifiedUtc)
        {
            byte[] xmlBytes = string.IsNullOrEmpty(diagramXml) ? new byte[0] : Encoding.UTF8.GetBytes(diagramXml);
            byte[] deflated = Deflate(xmlBytes);
            bool useDeflate = deflated.Length < xmlBytes.Length;
            byte[] payload = useDeflate ? deflated : xmlBytes;
            using (var ms = new MemoryStream())
            using (var bw = new BinaryWriter(ms, Encoding.UTF8))
            {
                bw.Write(Encoding.ASCII.GetBytes(Header));
                bw.Write((uint)(useDeflate ? 1 : 0));
                bw.Write((int)payload.Length);
                bw.Write(payload);
                byte[] png = previewPng ?? new byte[0];
                bw.Write((int)png.Length); bw.Write(png);
                byte[] emf = previewEmf ?? new byte[0];
                bw.Write((int)emf.Length); bw.Write(emf);
                bw.Write((int)extentHimetric.cx); bw.Write((int)extentHimetric.cy);
                bw.Write(modifiedUtc.ToUniversalTime().Ticks);
                bw.Flush();
                return ms.ToArray();
            }
        }

        public static DiagramData Deserialize(byte[] bytes)
        {
            if (bytes == null || bytes.Length < 8 + 4 + 4)
                throw new InvalidDataException("OLE storage payload too short");
            using (var ms = new MemoryStream(bytes))
            using (var br = new BinaryReader(ms, Encoding.UTF8))
            {
                string header = Encoding.ASCII.GetString(br.ReadBytes(8));
                if (header != Header) throw new InvalidDataException("Unknown OLE storage header: " + header);
                uint flags = br.ReadUInt32();
                int xmlLen = br.ReadInt32();
                if (xmlLen < 0 || xmlLen > bytes.Length) throw new InvalidDataException("Invalid XML length");
                byte[] payload = br.ReadBytes(xmlLen);
                string xml = flags == 1 ? Encoding.UTF8.GetString(Inflate(payload)) : Encoding.UTF8.GetString(payload);
                int pngLen = br.ReadInt32();
                if (pngLen < 0 || pngLen > ms.Length - ms.Position) throw new InvalidDataException("Invalid PNG length");
                byte[] png = br.ReadBytes(pngLen);
                int emfLen = br.ReadInt32();
                if (emfLen < 0 || emfLen > ms.Length - ms.Position - 16) throw new InvalidDataException("Invalid EMF length");
                byte[] emf = br.ReadBytes(emfLen);
                int cx = br.ReadInt32(); int cy = br.ReadInt32();
                long ticks = br.ReadInt64();
                if (ticks < 0 || ticks > DateTime.MaxValue.Ticks)
                    throw new InvalidDataException("Invalid ModifiedUtc ticks");
                return new DiagramData {
                    Xml = xml, PreviewPng = png, PreviewEmf = emf,
                    ExtentHimetric = new Native.SIZE { cx = cx, cy = cy },
                    ModifiedUtc = new DateTime(ticks, DateTimeKind.Utc)
                };
            }
        }

        public static void SaveTo(IStorage stg, DiagramData data)
        {
            if (stg == null) throw new ArgumentNullException("stg");
            byte[] blob = Serialize(data.Xml, data.PreviewPng, data.PreviewEmf, data.ExtentHimetric, data.ModifiedUtc);
            byte[] xmlBytes = Encoding.UTF8.GetBytes(data.Xml ?? "");
            WriteStream(stg, "DiagramXml", xmlBytes);
            WriteStream(stg, "PreviewPng", data.PreviewPng ?? new byte[0]);
            WriteStream(stg, "PreviewEmf", data.PreviewEmf ?? new byte[0]);
            WriteStream(stg, "Meta", blob);
            stg.Commit(0);
        }

        public static DiagramData LoadFrom(IStorage stg)
        {
            if (stg == null) throw new ArgumentNullException("stg");
            byte[] blob = TryReadStream(stg, "Meta");
            if (blob != null && blob.Length > 20)
            {
                try { return Deserialize(blob); }
                catch (InvalidDataException) { }
                catch (IOException) { }
                catch (ArgumentOutOfRangeException) { }
            }
            byte[] xmlBytes = TryReadStream(stg, "DiagramXml");
            return new DiagramData {
                Xml = xmlBytes == null || xmlBytes.Length == 0 ? DefaultDiagramXml : Encoding.UTF8.GetString(xmlBytes),
                PreviewPng = TryReadStream(stg, "PreviewPng") ?? new byte[0],
                PreviewEmf = TryReadStream(stg, "PreviewEmf") ?? new byte[0],
                ExtentHimetric = new Native.SIZE { cx = 10000, cy = 6000 },
                ModifiedUtc = DateTime.UtcNow
            };
        }

        static byte[] Deflate(byte[] input)
        {
            using (var ms = new MemoryStream())
            {
                using (var ds = new DeflateStream(ms, CompressionLevel.Optimal, true)) ds.Write(input, 0, input.Length);
                return ms.ToArray();
            }
        }

        static byte[] Inflate(byte[] input)
        {
            using (var ms = new MemoryStream(input))
            using (var ds = new DeflateStream(ms, CompressionMode.Decompress))
            using (var outMs = new MemoryStream())
            {
                ds.CopyTo(outMs);
                return outMs.ToArray();
            }
        }

        static void WriteStream(IStorage stg, string name, byte[] data)
        {
            IntPtr ptr;
            int hr = stg.CreateStream(name, STGM_CREATE | STGM_READWRITE | STGM_SHARE_EXCLUSIVE, 0, 0, out ptr);
            if (hr < 0) throw new COMException("CreateStream " + name, hr);
            IStream stream = (IStream)Marshal.GetObjectForIUnknown(ptr);
            Marshal.Release(ptr);
            try
            {
                if (data.Length > 0)
                {
                    IntPtr buf = Marshal.AllocHGlobal(data.Length);
                    try
                    {
                        Marshal.Copy(data, 0, buf, data.Length);
                        uint written;
                        hr = stream.Write(buf, (uint)data.Length, out written);
                        if (hr < 0 || written != data.Length) throw new COMException("IStream.Write " + name, hr);
                    }
                    finally { Marshal.FreeHGlobal(buf); }
                }
                stream.Commit(0);
            }
            finally { Marshal.ReleaseComObject(stream); }
        }

        static byte[] TryReadStream(IStorage stg, string name)
        {
            IntPtr ptr;
            int hr = stg.OpenStream(name, IntPtr.Zero, 0x0 /*STGM_READ*/ | STGM_SHARE_EXCLUSIVE, 0, out ptr);
            if (hr < 0) return null;
            IStream stream = (IStream)Marshal.GetObjectForIUnknown(ptr);
            Marshal.Release(ptr);
            try
            {
                IntPtr end;
                hr = stream.Seek(0, STREAM_SEEK_END, out end);
                if (hr < 0) return null;
                int size = end.ToInt32();
                stream.Seek(0, STREAM_SEEK_SET, out end);
                byte[] result = new byte[size];
                if (size == 0) return result;
                IntPtr buf = Marshal.AllocHGlobal(size);
                try
                {
                    uint read;
                    hr = stream.Read(buf, (uint)size, out read);
                    if (hr < 0) return null;
                    Marshal.Copy(buf, result, 0, (int)read);
                    return result;
                }
                finally { Marshal.FreeHGlobal(buf); }
            }
            finally { Marshal.ReleaseComObject(stream); }
        }
    }
}
