using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;

namespace DrawioOleServer
{
    partial class DrawioOleObject
    {
        // --- IDataObject ---
        public int GetData(ref Native.FORMATETC f, out Native.STGMEDIUM m)
        {
            Program.NoteActivity();
            EnsurePreview();
            m = new Native.STGMEDIUM();
            Program.LogWrite("IDataObject.GetData cf=" + f.cfFormat + " tymed=" + f.tymed);
            if (f.dwAspect != Native.DVASPECT_CONTENT) return Native.DV_E_ASPECT;
            byte[] emf, wmf;
            string xml;
            Native.SIZE extent;
            lock (m_sync) { emf = m_emf; wmf = m_wmf; xml = m_data.Xml ?? ""; extent = m_contentExtent; }
            if (f.cfFormat == Native.CF_ENHMETAFILE && emf != null && (f.tymed & Native.TYMED_ENHMF) != 0)
            {
                m.tymed = Native.TYMED_ENHMF;
                m.union = Native.SetEnhMetaFileBits((uint)emf.Length, emf);
                return m.union != IntPtr.Zero ? Native.S_OK : Native.E_FAIL;
            }
            if (f.cfFormat == Native.CF_METAFILEPICT && wmf != null && wmf.Length > 0 && (f.tymed & Native.TYMED_MFPICT) != 0)
            {
                m.tymed = Native.TYMED_MFPICT;
                m.union = SvgNetPreviewConverter.BuildMetafilePict(wmf, extent);
                return m.union != IntPtr.Zero ? Native.S_OK : Native.E_FAIL;
            }
            if (f.cfFormat == Native.CF_UNICODETEXT && (f.tymed & Native.TYMED_HGLOBAL) != 0)
            {
                byte[] bytes = Encoding.Unicode.GetBytes(xml + "\0");
                m.tymed = Native.TYMED_HGLOBAL;
                m.union = AllocGlobal(bytes);
                return Native.S_OK;
            }
            if (f.cfFormat == EmbeddedClipboardFormat && (f.tymed & Native.TYMED_HGLOBAL) != 0)
            {
                m.tymed = Native.TYMED_HGLOBAL;
                m.union = AllocGlobal(BuildClipboardStorageBytes());
                return Native.S_OK;
            }
            if (f.cfFormat == ObjectDescriptorClipboardFormat && (f.tymed & Native.TYMED_HGLOBAL) != 0)
            {
                m.tymed = Native.TYMED_HGLOBAL;
                m.union = AllocGlobal(BuildObjectDescriptor());
                return Native.S_OK;
            }
            return f.cfFormat == Native.CF_ENHMETAFILE || f.cfFormat == Native.CF_METAFILEPICT ||
                   f.cfFormat == Native.CF_UNICODETEXT || f.cfFormat == EmbeddedClipboardFormat ||
                   f.cfFormat == ObjectDescriptorClipboardFormat ? Native.DV_E_TYMED : Native.DV_E_FORMATETC;
        }
        public int GetDataHere(ref Native.FORMATETC f, ref Native.STGMEDIUM m) { return Native.DV_E_FORMATETC; }
        public int QueryGetData(ref Native.FORMATETC f)
        {
            if (f.dwAspect != Native.DVASPECT_CONTENT) return Native.DV_E_ASPECT;
            uint supported = 0;
            if (f.cfFormat == Native.CF_ENHMETAFILE) supported = Native.TYMED_ENHMF;
            else if (f.cfFormat == Native.CF_METAFILEPICT) supported = Native.TYMED_MFPICT;
            else if (f.cfFormat == Native.CF_UNICODETEXT || f.cfFormat == EmbeddedClipboardFormat ||
                     f.cfFormat == ObjectDescriptorClipboardFormat) supported = Native.TYMED_HGLOBAL;
            else return Native.DV_E_FORMATETC;
            return (f.tymed & supported) != 0 ? Native.S_OK : Native.DV_E_TYMED;
        }
        public int GetCanonicalFormatEtc(ref Native.FORMATETC f, out Native.FORMATETC o)
        {
            // objidl.h: for data objects with no device-specific rendering, copy the input
            // FORMATETC, set ptd = NULL and return DATA_S_SAMEFORMATETC (0x00040130).
            // The previous return value 0x00040170 is CACHE_S_FORMATETC_NOTSUPPORTED.
            o = f;
            o.ptd = IntPtr.Zero;
            Program.LogWrite("IDataObject.GetCanonicalFormatEtc cf=" + f.cfFormat + " in.ptd=" + f.ptd + " tymed=" + f.tymed);
            return Native.DATA_S_SAMEFORMATETC;
        }
        public int SetData(ref Native.FORMATETC f, ref Native.STGMEDIUM m, int release) { return Native.E_NOTIMPL; }

        public static short EmbeddedClipboardFormat
        {
            get { if (s_cfEmbeddedObject == 0) s_cfEmbeddedObject = (short)Native.RegisterClipboardFormat("CF_EMBEDDEDOBJECT"); return s_cfEmbeddedObject; }
        }
        public static short ObjectDescriptorClipboardFormat
        {
            get { if (s_cfObjectDescriptor == 0) s_cfObjectDescriptor = (short)Native.RegisterClipboardFormat("CF_OBJECTDESCRIPTOR"); return s_cfObjectDescriptor; }
        }

        static IntPtr AllocGlobal(byte[] bytes)
        {
            IntPtr hg = Native.GlobalAlloc(0x0002, new UIntPtr((uint)bytes.Length));
            if (hg == IntPtr.Zero) throw new OutOfMemoryException("GlobalAlloc failed");
            IntPtr p = Native.GlobalLock(hg);
            if (p == IntPtr.Zero) { Native.GlobalFree(hg); throw new OutOfMemoryException("GlobalLock failed"); }
            try { Marshal.Copy(bytes, 0, p, bytes.Length); }
            finally { Native.GlobalUnlock(hg); }
            return hg;
        }

        byte[] BuildClipboardStorageBytes()
        {
            string path = Path.Combine(Path.GetTempPath(), "drawio-ole-clip-" + Guid.NewGuid().ToString("N") + ".bin");
            try
            {
                Guid clsid = Program.CLSID;
                IStorage stg;
                Native.StgCreateDocfile(path, 0x1000 | 0x2 | 0x10, 0, out stg);
                Native.WriteClassStg(stg, ref clsid);
                Native.OleSave(this, stg, 1);
                Marshal.FinalReleaseComObject(stg);
                stg = null;
                using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                using (var ms = new MemoryStream())
                {
                    fs.CopyTo(ms);
                    return ms.ToArray();
                }
            }
            catch (Exception ex) { Program.LogWrite("BuildClipboardStorageBytes error: " + ex); throw; }
            finally { try { File.Delete(path); } catch { } }
        }

        byte[] BuildObjectDescriptor()
        {
            using (var ms = new MemoryStream())
            using (var bw = new BinaryWriter(ms))
            {
                bw.Write((uint)52);
                bw.Write(Program.CLSID.ToByteArray());
                bw.Write((uint)Native.DVASPECT_CONTENT);
                Native.SIZE extent;
                lock (m_sync) extent = m_extent;
                bw.Write((int)extent.cx); bw.Write((int)extent.cy);
                bw.Write((int)0); bw.Write((int)0);
                bw.Write((uint)0); bw.Write((uint)0); bw.Write((uint)0);
                bw.Flush();
                return ms.ToArray();
            }
        }

        public int EnumFormatEtc(uint dir, out IEnumFORMATETC p)
        {
            p = dir == 1 ? (IEnumFORMATETC)new EnumFormatEtcImpl() : null;
            return p != null ? Native.S_OK : Native.E_NOTIMPL;
        }
        public int DAdvise(ref Native.FORMATETC f, uint advf, IntPtr pAdvSink, out uint conn)
        {
            IAdviseSink sink = pAdvSink != IntPtr.Zero
                ? (IAdviseSink)Marshal.GetObjectForIUnknown(pAdvSink) : null;
            int hr = m_dataAdviseHolder.Advise((IDataObject)this, ref f, advf, sink, out conn);
            if (hr < 0) ReleaseCom(sink);
            Program.LogWrite("IDataObject.DAdvise cf=" + f.cfFormat + " advf=" + advf + " hr=0x" + hr.ToString("X8") + " conn=" + conn);
            return hr;
        }
        public int DUnadvise(uint conn)
        {
            int hr = m_dataAdviseHolder.Unadvise(conn);
            Program.LogWrite("IDataObject.DUnadvise hr=0x" + hr.ToString("X8") + " conn=" + conn);
            return hr;
        }
        public int EnumDAdvise(out IntPtr p)
        {
            p = IntPtr.Zero;
            return Native.OLE_E_ADVISENOTSUPPORTED;
        }

    }
}
