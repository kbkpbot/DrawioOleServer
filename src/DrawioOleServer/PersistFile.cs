using System;
using System.IO;
using System.IO.Compression;
using System.Text;

namespace DrawioOleServer
{
    public static class FileDiagramReader
    {
        public static string ReadDiagram(string path)
        {
            if (string.IsNullOrEmpty(path) || !File.Exists(path))
                throw new FileNotFoundException("Diagram file not found", path);
            string ext = Path.GetExtension(path).ToLowerInvariant();
            if (ext == ".drawio" || ext == ".xml" || ext == ".mxfile")
            {
                string text = File.ReadAllText(path, Encoding.UTF8);
                if (!text.Contains("<mxGraphModel") && !text.Contains("<mxfile"))
                    throw new InvalidDataException("Not a draw.io XML file");
                return text;
            }
            if (ext == ".png")
            {
                string embedded = ReadPngDrawioText(File.ReadAllBytes(path));
                if (embedded == null) throw new InvalidDataException("PNG has no embedded drawio text chunk");
                return DecodeDrawioText(embedded);
            }
            throw new ArgumentException("Unsupported diagram file extension: " + ext);
        }

        public static string DecodeDrawioText(string text)
        {
            if (text == null || text.Length == 0) throw new InvalidDataException("Empty drawio payload");
            if (text[0] == '<') return text;
            if (text[0] == '%') return Uri.UnescapeDataString(text);
            byte[] bytes;
            try { bytes = Convert.FromBase64String(text); }
            catch (FormatException) { return Uri.UnescapeDataString(text); }
            using (var ms = new MemoryStream(bytes))
            using (var ds = new DeflateStream(ms, CompressionMode.Decompress))
            using (var outMs = new MemoryStream())
            {
                ds.CopyTo(outMs);
                return Encoding.UTF8.GetString(outMs.ToArray());
            }
        }

        static string ReadPngDrawioText(byte[] png)
        {
            if (png.Length < 8) return null;
            int pos = 8;
            while (pos + 12 <= png.Length)
            {
                int len = (png[pos] << 24) | (png[pos + 1] << 16) | (png[pos + 2] << 8) | png[pos + 3];
                string type = Encoding.ASCII.GetString(png, pos + 4, 4);
                if (len < 0 || pos + 12 + len > png.Length) break;
                if (type == "tEXt" || type == "zTXt")
                {
                    int dataStart = pos + 8;
                    int nul = Array.IndexOf(png, (byte)0, dataStart, Math.Min(len, 64));
                    if (nul > dataStart)
                    {
                        string key = Encoding.ASCII.GetString(png, dataStart, nul - dataStart);
                        if (key == "drawio" || key == "mxGraphModel" || key == "mxfile")
                        {
                            int valueStart = nul + 1;
                            bool compressed = type == "zTXt" && valueStart < dataStart + len;
                            if (compressed) valueStart++; // skip zlib compression method byte
                            string raw = Encoding.ASCII.GetString(png, valueStart, dataStart + len - valueStart);
                            if (compressed)
                            {
                                byte[] bytes = new byte[dataStart + len - valueStart];
                                Array.Copy(png, valueStart, bytes, 0, bytes.Length);
                                using (var ms = new MemoryStream(bytes))
                                {
                                    if (ms.Length > 2) { ms.ReadByte(); ms.ReadByte(); } // zlib header
                                    using (var ds = new DeflateStream(ms, CompressionMode.Decompress))
                                    using (var outMs = new MemoryStream())
                                    {
                                        ds.CopyTo(outMs);
                                        raw = Encoding.UTF8.GetString(outMs.ToArray());
                                    }
                                }
                            }
                            return raw;
                        }
                    }
                }
                if (type == "IEND") break;
                pos += 12 + len;
            }
            return null;
        }
    }
}
