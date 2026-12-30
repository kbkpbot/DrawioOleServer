using System;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;

namespace DrawioOleServer
{
    [ComVisible(true), ClassInterface(ClassInterfaceType.None),
     Guid("9C4A6E10-3B7D-4F25-8A91-2E6D5B8C0F13")]
    public class DrawioOleObject : IOleObject, IPersistStorage, IPersistFile,
        IViewObject2, IDataObject, IOleInPlaceObject, IOleInPlaceActiveObject
    {
        readonly IPreviewConverter m_preview = new SvgNetPreviewConverter();
        IOleClientSite m_site;
        IAdviseSink m_advise;
        DiagramData m_data;
        byte[] m_emf;
        byte[] m_wmf;
        bool m_dirty = true;
        string m_curFile;
        static short s_cfEmbeddedObject;
        static short s_cfObjectDescriptor;
        Native.SIZE m_extent = new Native.SIZE { cx = 10000, cy = 6000 };

        public DrawioOleObject()
        {
            PreviewSelfCheck.VerifyDependencies();
            Program.AddActiveObject(1);
            m_data = new DiagramData {
                Xml = OleStorage.DefaultDiagramXml,
                PreviewPng = new byte[0],
                ExtentHimetric = m_extent,
                ModifiedUtc = DateTime.UtcNow
            };
            RebuildPreview(OleStorage.DefaultDiagramSvg, null);
        }

        ~DrawioOleObject() { Program.AddActiveObject(-1); }

        void RebuildPreview(string svg, byte[] png)
        {
            if (png != null) m_data.PreviewPng = png;
            PreviewResult r = m_preview.Convert(svg, m_data.PreviewPng, m_extent);
            m_data.PreviewEmf = r.Emf;
            m_emf = r.Emf;
            m_wmf = r.Wmf;
        }

        public void ApplyEditorResult(string xml, string svg, byte[] png)
        {
            if (!string.IsNullOrEmpty(xml)) m_data.Xml = xml;
            RebuildPreview(svg, png);
            m_data.ExtentHimetric = m_extent;
            m_data.ModifiedUtc = DateTime.UtcNow;
            m_dirty = true;
            NotifyChanged();
        }

        void NotifyChanged()
        {
            try { if (m_advise != null) m_advise.OnViewChange(Native.DVASPECT_CONTENT, -1); }
            catch (Exception ex) { Program.LogWrite("OnViewChange failed: " + ex.Message); }
            try { if (m_site != null) m_site.SaveObject(); }
            catch (Exception ex) { Program.LogWrite("SaveObject failed: " + ex.Message); }
        }

        // --- IOleObject ---
        public int SetClientSite(IOleClientSite pClientSite) { m_site = pClientSite; return Native.S_OK; }
        public int GetClientSite(out IOleClientSite ppClientSite) { ppClientSite = m_site; return Native.S_OK; }
        public int SetHostNames(string szContainerApp, string szContainerObj) { return Native.S_OK; }
        public int Close(uint dwSaveOption) { EditorWindow.CloseIfOwner(this); return Native.S_OK; }
        public int SetMoniker(uint dwWhichMoniker, IntPtr pmk) { return Native.S_OK; }
        public int GetMoniker(uint dwAssign, uint dwWhichMoniker, out IntPtr ppmk) { ppmk = IntPtr.Zero; return Native.E_NOTIMPL; }
        public int InitFromData(IntPtr pDataObject, int fCreation, uint dwReserved) { return Native.E_NOTIMPL; }
        public int GetClipboardData(uint dwReserved, out IntPtr ppDataObject)
        {
            ppDataObject = Marshal.GetIUnknownForObject(this);
            return Native.S_OK;
        }

        public int DoVerb(int iVerb, IntPtr lpmsg, IOleClientSite pActiveSite, int lindex, IntPtr hwndParent, IntPtr lprcPosRect)
        {
            Program.LogWrite("DoVerb " + iVerb);
            if (pActiveSite != null) m_site = pActiveSite;
            if (iVerb == Native.OLEIVERB_PRIMARY || iVerb == Native.OLEIVERB_SHOW ||
                iVerb == Native.OLEIVERB_OPEN || iVerb == Native.OLEIVERB_INPLACEACTIVATE ||
                iVerb == Native.OLEIVERB_UIACTIVATE)
            {
                EditorWindow.Open(this);
                return Native.S_OK;
            }
            if (iVerb == Native.OLEIVERB_HIDE) { EditorWindow.CloseIfOwner(this); return Native.S_OK; }
            return Native.E_NOTIMPL;
        }

        public int EnumVerbs(out IEnumOLEVERB ppEnumOleVerb) { ppEnumOleVerb = new EnumOleVerbImpl(); return Native.S_OK; }
        public int Update() { return Native.S_OK; }
        public int IsUpToDate() { return m_dirty ? Native.S_FALSE : Native.S_OK; }
        public int GetUserClassID(out Guid pClsid) { pClsid = Program.CLSID; return Native.S_OK; }
        public int GetUserType(uint dwFormOfType, out IntPtr pszUserType)
        {
            pszUserType = Marshal.StringToCoTaskMemUni("Draw.io Diagram");
            return Native.S_OK;
        }
        public int SetExtent(uint dwDrawAspect, ref Native.SIZE psizel) { m_extent = psizel; return Native.S_OK; }
        public int GetExtent(uint dwDrawAspect, out Native.SIZE psizel) { psizel = m_extent; return Native.S_OK; }
        public int Advise(IAdviseSink pAdvSink, out uint pdwConnection) { m_advise = pAdvSink; pdwConnection = 1; return Native.S_OK; }
        public int Unadvise(uint dwConnection) { m_advise = null; return Native.S_OK; }
        public int EnumAdvise(out IntPtr ppenumAdvise) { ppenumAdvise = IntPtr.Zero; return Native.E_NOTIMPL; }
        public int GetMiscStatus(uint dwAspect, out uint pdwStatus)
        {
            pdwStatus = Native.OLEMISC_SETCLIENTSITEFIRST | Native.OLEMISC_CANTLINKINSIDE | Native.OLEMISC_RECOMPOSEONRESIZE;
            return Native.S_OK;
        }
        public int SetColorScheme(IntPtr pLogpal) { return Native.S_OK; }

        // --- IPersistStorage ---
        public int GetClassID(out Guid pClassID) { pClassID = Program.CLSID; return Native.S_OK; }
        public int IsDirty() { return m_dirty ? Native.S_OK : Native.S_FALSE; }
        public int InitNew(IStorage pStg)
        {
            OleStorage.SaveTo(pStg, m_data);
            m_dirty = false;
            return Native.S_OK;
        }
        public int Load(IStorage pStg)
        {
            m_data = OleStorage.LoadFrom(pStg);
            m_extent = m_data.ExtentHimetric;
            RebuildPreview(m_data.PreviewPng == null || m_data.PreviewPng.Length == 0 ? OleStorage.DefaultDiagramSvg : null, null);
            m_dirty = false;
            return Native.S_OK;
        }
        public int Save(IStorage pStgSave, int fSameAsLoad)
        {
            OleStorage.SaveTo(pStgSave, m_data);
            m_dirty = false;
            return Native.S_OK;
        }
        public int SaveCompleted(IStorage pStgNew) { return Native.S_OK; }
        public int HandsOffStorage() { return Native.S_OK; }

        // --- IPersistFile ---
        public int Load(string pszFileName, uint dwMode)
        {
            try
            {
                string xml = FileDiagramReader.ReadDiagram(pszFileName);
                m_data.Xml = xml;
                m_curFile = pszFileName;
                RebuildPreview(OleStorage.DefaultDiagramSvg, null);
                m_dirty = false;
                return Native.S_OK;
            }
            catch (Exception ex) { Program.LogWrite("IPersistFile.Load failed: " + ex.Message); return Native.E_FAIL; }
        }
        public int Save(string pszFileName, int fRemember)
        {
            try
            {
                File.WriteAllText(pszFileName, m_data.Xml ?? OleStorage.DefaultDiagramXml, Encoding.UTF8);
                if (fRemember != 0) m_curFile = pszFileName;
                m_dirty = false;
                return Native.S_OK;
            }
            catch (Exception ex) { Program.LogWrite("IPersistFile.Save failed: " + ex.Message); return Native.E_FAIL; }
        }
        public int SaveCompleted(string pszFileName) { return Native.S_OK; }
        public int GetCurFile(out IntPtr ppszFileName)
        {
            ppszFileName = m_curFile == null ? IntPtr.Zero : Marshal.StringToCoTaskMemUni(m_curFile);
            return m_curFile == null ? Native.E_FAIL : Native.S_OK;
        }

        // --- IViewObject2 ---
        public int Draw(uint dwDrawAspect, int lindex, IntPtr pvAspect, IntPtr ptd, IntPtr hdcTargetDev, IntPtr hdcDraw, IntPtr lprcBounds, IntPtr lprcWBounds, IntPtr pfnContinue, uint dwContinue)
        {
            if (lprcBounds == IntPtr.Zero || hdcDraw == IntPtr.Zero || m_emf == null) return Native.S_OK;
            Native.RECT rc = (Native.RECT)Marshal.PtrToStructure(lprcBounds, typeof(Native.RECT));
            IntPtr hemf = Native.SetEnhMetaFileBits((uint)m_emf.Length, m_emf);
            if (hemf != IntPtr.Zero)
            {
                Native.PlayEnhMetaFile(hdcDraw, hemf, ref rc);
                Native.DeleteEnhMetaFile(hemf);
            }
            return Native.S_OK;
        }
        public int GetColorSet(uint a, int b, IntPtr c, IntPtr d, IntPtr e, out IntPtr p) { p = IntPtr.Zero; return Native.E_NOTIMPL; }
        public int Freeze(uint a, int b, IntPtr c, out uint p) { p = 0; return Native.E_NOTIMPL; }
        public int Unfreeze(uint a) { return Native.S_OK; }
        public int SetAdvise(uint aspects, uint advf, IntPtr pAdvSink) { return Native.S_OK; }
        public int GetAdvise(out uint a, out uint b, out IntPtr c) { a = 0; b = 0; c = IntPtr.Zero; return Native.E_NOTIMPL; }
        public int GetExtent(uint dwDrawAspect, int lindex, IntPtr ptd, out Native.SIZE psizel) { psizel = m_extent; return Native.S_OK; }

        // --- IDataObject ---
        public int GetData(ref Native.FORMATETC f, out Native.STGMEDIUM m)
        {
            m = new Native.STGMEDIUM();
            Program.LogWrite("IDataObject.GetData cf=" + f.cfFormat + " tymed=" + f.tymed + " emf=" + (m_emf == null ? 0 : m_emf.Length));
            if (f.cfFormat == Native.CF_ENHMETAFILE && m_emf != null)
            {
                m.tymed = Native.TYMED_ENHMF;
                m.union = Native.SetEnhMetaFileBits((uint)m_emf.Length, m_emf);
                m.pUnkForRelease = null;
                return m.union != IntPtr.Zero ? Native.S_OK : Native.E_FAIL;
            }
            if (f.cfFormat == Native.CF_METAFILEPICT && m_wmf != null && m_wmf.Length > 0)
            {
                m.tymed = Native.TYMED_MFPICT;
                m.union = SvgNetPreviewConverter.BuildMetafilePict(m_wmf, m_extent);
                m.pUnkForRelease = null;
                return m.union != IntPtr.Zero ? Native.S_OK : Native.E_FAIL;
            }
            if (f.cfFormat == EmbeddedClipboardFormat)
            {
                byte[] bytes = BuildClipboardStorageBytes();
                IntPtr hg = AllocGlobal(bytes);
                m.tymed = Native.TYMED_HGLOBAL;
                m.union = hg;
                m.pUnkForRelease = null;
                return Native.S_OK;
            }
            if (f.cfFormat == ObjectDescriptorClipboardFormat)
            {
                byte[] bytes = BuildObjectDescriptor();
                IntPtr hg = AllocGlobal(bytes);
                m.tymed = Native.TYMED_HGLOBAL;
                m.union = hg;
                m.pUnkForRelease = null;
                return Native.S_OK;
            }
            if (f.cfFormat == Native.CF_UNICODETEXT)
            {
                byte[] bytes = Encoding.Unicode.GetBytes(m_data.Xml ?? "");
                IntPtr hg = Native.GlobalAlloc(0x0002, new UIntPtr((uint)bytes.Length));
                IntPtr ptr = Native.GlobalLock(hg);
                Marshal.Copy(bytes, 0, ptr, bytes.Length);
                Native.GlobalUnlock(hg);
                m.tymed = Native.TYMED_HGLOBAL;
                m.union = hg;
                m.pUnkForRelease = null;
                return Native.S_OK;
            }
            return Native.DV_E_FORMATETC;
        }
        public int GetDataHere(ref Native.FORMATETC f, ref Native.STGMEDIUM m) { return Native.DV_E_FORMATETC; }
        public int QueryGetData(ref Native.FORMATETC f)
        {
            return (f.cfFormat == Native.CF_ENHMETAFILE || f.cfFormat == Native.CF_METAFILEPICT ||
                    f.cfFormat == Native.CF_UNICODETEXT || f.cfFormat == EmbeddedClipboardFormat ||
                    f.cfFormat == ObjectDescriptorClipboardFormat)
                ? Native.S_OK : Native.DV_E_FORMATETC;
        }
        public int GetCanonicalFormatEtc(ref Native.FORMATETC f, out Native.FORMATETC o) { o = f; return Native.S_OK; }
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
            IntPtr p = Native.GlobalLock(hg);
            Marshal.Copy(bytes, 0, p, bytes.Length);
            Native.GlobalUnlock(hg);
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
                bw.Write((uint)52);              // cbSize
                bw.Write(Program.CLSID.ToByteArray());
                bw.Write((uint)Native.DVASPECT_CONTENT);
                bw.Write((int)m_extent.cx); bw.Write((int)m_extent.cy);
                bw.Write((int)0); bw.Write((int)0); // pointl
                bw.Write((uint)0);              // dwStatus
                bw.Write((uint)0);              // dwFullUserTypeName offset
                bw.Write((uint)0);              // dwSrcOfCopy offset
                bw.Flush();
                return ms.ToArray();
            }
        }

        public int EnumFormatEtc(uint dir, out IEnumFORMATETC p)
        {
            p = dir == 1 ? (IEnumFORMATETC)new EnumFormatEtcImpl() : null;
            return p != null ? Native.S_OK : Native.E_NOTIMPL;
        }
        public int DAdvise(ref Native.FORMATETC f, uint advf, IntPtr sink, out uint conn) { conn = 0; return Native.E_NOTIMPL; }
        public int DUnadvise(uint conn) { return Native.E_NOTIMPL; }
        public int EnumDAdvise(out IntPtr p) { p = IntPtr.Zero; return Native.E_NOTIMPL; }

        // --- IOleInPlaceObject / IOleInPlaceActiveObject (minimal stubs) ---
        public int GetWindow(out IntPtr phwnd) { phwnd = EditorWindow.GetHwnd(this); return phwnd != IntPtr.Zero ? Native.S_OK : Native.E_FAIL; }
        public int ContextSensitiveHelp(int fEnterMode) { return Native.S_OK; }
        public int InPlaceDeactivate() { return Native.S_OK; }
        public int UIDeactivate() { return Native.S_OK; }
        public int SetObjectRects(IntPtr lprcPosRect, IntPtr lprcClipRect) { return Native.S_OK; }
        public int ReactivateAndUndo() { return Native.S_OK; }
        public int TranslateAccelerator(ref Native.MSG lpmsg) { return Native.S_FALSE; }
        public int OnFrameWindowActivate(int fActivate) { return Native.S_OK; }
        public int OnDocWindowActivate(int fActivate) { return Native.S_OK; }
        public int ResizeBorder(IntPtr prcBorder, IntPtr pUIWindow, int fFrameWindow) { return Native.S_OK; }
        public int EnableModeless(int fEnable) { return Native.S_OK; }
    }

    [ComVisible(true), ClassInterface(ClassInterfaceType.None)]
    public sealed class EnumFormatEtcImpl : IEnumFORMATETC
    {
        readonly Native.FORMATETC[] m_items = {
            new Native.FORMATETC { cfFormat = Native.CF_ENHMETAFILE, dwAspect = Native.DVASPECT_CONTENT, tymed = Native.TYMED_ENHMF },
            new Native.FORMATETC { cfFormat = Native.CF_METAFILEPICT, dwAspect = Native.DVASPECT_CONTENT, tymed = Native.TYMED_MFPICT },
            new Native.FORMATETC { cfFormat = Native.CF_UNICODETEXT, dwAspect = Native.DVASPECT_CONTENT, tymed = Native.TYMED_HGLOBAL },
            new Native.FORMATETC { cfFormat = DrawioOleObject.EmbeddedClipboardFormat, dwAspect = Native.DVASPECT_CONTENT, tymed = Native.TYMED_HGLOBAL },
            new Native.FORMATETC { cfFormat = DrawioOleObject.ObjectDescriptorClipboardFormat, dwAspect = Native.DVASPECT_CONTENT, tymed = Native.TYMED_HGLOBAL }
        };
        int m_index;
        public int Next(uint celt, IntPtr rgelt, out uint fetched)
        {
            fetched = 0;
            int size = Marshal.SizeOf(typeof(Native.FORMATETC));
            while (fetched < celt && m_index < m_items.Length)
            {
                Marshal.StructureToPtr(m_items[m_index++], new IntPtr(rgelt.ToInt64() + fetched * size), false);
                fetched++;
            }
            return fetched == celt ? Native.S_OK : Native.S_FALSE;
        }
        public int Skip(uint celt) { m_index += (int)celt; return m_index <= m_items.Length ? Native.S_OK : Native.S_FALSE; }
        public int Reset() { m_index = 0; return Native.S_OK; }
        public int Clone(out IEnumFORMATETC ppenum) { ppenum = new EnumFormatEtcImpl(); return Native.S_OK; }
    }

    [ComVisible(true), ClassInterface(ClassInterfaceType.None)]
    public sealed class EnumOleVerbImpl : IEnumOLEVERB
    {
        readonly Native.OLEVERB[] m_items = {
            new Native.OLEVERB { iVerb = Native.OLEIVERB_PRIMARY, lpszVerbName = "&Edit", fuFlags = 0, grfAttribs = 0 },
            new Native.OLEVERB { iVerb = Native.OLEIVERB_OPEN, lpszVerbName = "&Open", fuFlags = 0, grfAttribs = 0 }
        };
        int m_index;
        public int Next(uint celt, IntPtr rgelt, out uint fetched)
        {
            fetched = 0;
            int size = Marshal.SizeOf(typeof(Native.OLEVERB));
            while (fetched < celt && m_index < m_items.Length)
            {
                Marshal.StructureToPtr(m_items[m_index++], new IntPtr(rgelt.ToInt64() + fetched * size), false);
                fetched++;
            }
            return fetched == celt ? Native.S_OK : Native.S_FALSE;
        }
        public int Skip(uint celt) { m_index += (int)celt; return m_index <= m_items.Length ? Native.S_OK : Native.S_FALSE; }
        public int Reset() { m_index = 0; return Native.S_OK; }
        public int Clone(out IEnumOLEVERB ppenum) { ppenum = new EnumOleVerbImpl(); return Native.S_OK; }
    }
}
