using System;
using System.Collections.Generic;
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
        readonly object m_sync = new object();
        // Compound-document and data advisory connections follow the OLE advise-holder
        // protocol (MSDN / DsoFramer); view advice is a single sink via IViewObject2::SetAdvise.
        readonly OleAdviseHolder m_oleAdviseHolder = new OleAdviseHolder();
        readonly DataAdviseHolder m_dataAdviseHolder = new DataAdviseHolder();
        IAdviseSink m_viewAdviseSink;
        uint m_viewAdviseAspect;
        uint m_viewAdviseFlags;
        IOleClientSite m_site;
        DiagramData m_data;
        byte[] m_emf;
        byte[] m_wmf;
        bool m_dirty = true;
        bool m_closed = false;
        string m_curFile;
        static short s_cfEmbeddedObject;
        static short s_cfObjectDescriptor;
        Native.SIZE m_extent = EditorCanvas.DefaultExtent;
        Native.SIZE m_contentExtent = EditorCanvas.DefaultExtent;
        bool m_extentFromContainer;
        string m_lastPreviewXml;
        bool m_notifyPending;
        bool m_layoutPending;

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
            RebuildPreview(PreviewRenderer.RenderSvg(m_data.Xml, 15000), null);
            m_lastPreviewXml = m_data.Xml;
        }

        public string DiagramXml { get { lock (m_sync) return m_data.Xml; } }
        public byte[] VectorPreviewEmf { get { lock (m_sync) return m_emf; } }
        public byte[] MetafilePictWmf { get { lock (m_sync) return m_wmf; } }
        public Native.SIZE ContentExtent { get { lock (m_sync) return m_contentExtent; } }
        public Native.SIZE Extent { get { lock (m_sync) return m_extent; } }
        public bool ExtentFromContainer { get { lock (m_sync) return m_extentFromContainer; } }

        // Called when draw.io reports the actual content bounds (load/save messages).
        public void UpdateContentExtentPx(double widthPx, double heightPx)
        {
            Native.SIZE natural = EditorCanvas.ExtentFromBoundsPx(widthPx, heightPx);
            lock (m_sync) ApplyContentExtent(natural);
        }

        void ApplyContentExtent(Native.SIZE natural)
        {
            m_contentExtent = natural;
            // Content size wins whenever the diagram itself changes; later container SetExtent
            // calls (manual resizing) can still override it until the next content edit.
            if (m_extent.cx != natural.cx || m_extent.cy != natural.cy)
            {
                m_extent = natural;
                m_data.ExtentHimetric = natural;
                m_layoutPending = true;
            }
            m_extentFromContainer = false;
        }

        // Always regenerate the vector preview through the bundled draw.io renderer.
        // No self-drawn XML->SVG->EMF approximation is used anywhere in production.
        public void ForceRefreshPreview()
        {
            string xml;
            bool notify;
            lock (m_sync)
            {
                xml = m_data.Xml ?? OleStorage.DefaultDiagramXml;
                // On Save & Exit, the save event intentionally deferred notification until the
                // editor window is gone; deliver it now so PowerPoint refreshes immediately.
                notify = m_notifyPending || xml != m_lastPreviewXml;
                m_notifyPending = false;
            }
            string svg = PreviewRenderer.RenderSvg(xml, 15000);
            if (string.IsNullOrWhiteSpace(svg))
            {
                Program.LogWrite("ForceRefreshPreview: draw.io SVG export failed, keeping existing preview");
                return;
            }
            lock (m_sync)
            {
                RebuildPreview(svg, null);
                m_lastPreviewXml = xml;
            }
            if (notify) NotifyChanged();
            Program.LogWrite("ForceRefreshPreview: regenerated vector preview from draw.io (" +
                svg.Length + " chars, notify=" + notify + ")");
        }

        internal void UpdateFromDrawioXml(string xml)
        {
            string svg = PreviewRenderer.RenderSvg(xml, 15000);
            if (string.IsNullOrWhiteSpace(svg))
                throw new InvalidOperationException("draw.io SVG export failed");
            ApplyEditorResult(xml, svg, null);
        }

        void RebuildPreview(string svg, byte[] png)
        {
            if (png != null) m_data.PreviewPng = png;
            if (string.IsNullOrWhiteSpace(svg))
            {
                Program.LogWrite("RebuildPreview: draw.io SVG unavailable, keeping existing preview");
                return;
            }
            PreviewResult r = m_preview.Convert(svg, m_data.PreviewPng, m_extent);
            if (r.WidthPx > 0 && r.HeightPx > 0)
                ApplyContentExtent(EditorCanvas.ExtentFromBoundsPx(r.WidthPx, r.HeightPx));
            m_data.PreviewEmf = r.Emf;
            m_emf = r.Emf;
            m_wmf = r.Wmf;
        }

        static bool IsValidEmf(byte[] data)
        {
            return data != null && data.Length > 108 && data[0] == 0x01 && data[1] == 0x00 && data[2] == 0x00 && data[3] == 0x00;
        }

        public void ApplyEditorResult(string xml, string svg, byte[] png, bool notify = true)
        {
            lock (m_sync)
            {
                if (!string.IsNullOrEmpty(xml)) m_data.Xml = xml;
                RebuildPreview(svg, png);
                m_data.ExtentHimetric = m_extent;
                m_data.ModifiedUtc = DateTime.UtcNow;
                m_dirty = true;
                m_lastPreviewXml = m_data.Xml;
                m_notifyPending = !notify;
            }
            if (notify) NotifyChanged();
        }

        void NotifyChanged()
        {
            IAdviseSink viewSink;
            IOleClientSite site;
            bool layoutPending;
            lock (m_sync)
            {
                viewSink = m_viewAdviseSink;
                site = m_site;
                layoutPending = m_layoutPending;
                m_layoutPending = false;
            }
            Program.LogWrite("NotifyChanged: viewSink=" + (viewSink != null) +
                " site=" + (site != null) + " layout=" + layoutPending);

            // Standard OLE notification flow (MSDN / DsoFramer):
            // 1) IDataAdviseHolder::SendOnDataChange pulls IDataObject::GetData(CF_METAFILEPICT)
            //    for each data sink, refreshing the default handler's cached presentation.
            try { m_dataAdviseHolder.SendOnDataChange((IDataObject)this); }
            catch (Exception ex) { Program.LogWrite("SendOnDataChange failed: " + ex.Message); }
            // 2) IViewObject2 view sink gets OnViewChange to redraw its viewport.
            if (viewSink != null)
            {
                try { viewSink.OnViewChange(Native.DVASPECT_CONTENT, -1); }
                catch (Exception ex) { Program.LogWrite("OnViewChange failed: " + ex.Message); }
            }
            // 3) IOleClientSite::SaveObject persists data + cached presentation, followed
            //    by IOleAdviseHolder::SendOnSave (per MSDN SendOnSave documentation).
            try { if (site != null) site.SaveObject(); }
            catch (Exception ex) { Program.LogWrite("SaveObject failed: " + ex.Message); }
            try { m_oleAdviseHolder.SendOnSave(); }
            catch (Exception ex) { Program.LogWrite("SendOnSave failed: " + ex.Message); }
            if (layoutPending)
            {
                try { if (site != null) site.RequestNewObjectLayout(); }
                catch (Exception ex) { Program.LogWrite("RequestNewObjectLayout failed: " + ex.Message); }
            }
        }

        internal void NotifyEditorClosed()
        {
            Program.LogWrite("NotifyEditorClosed");
            NotifyChanged();
        }

        static void ReleaseCom(object o)
        {
            if (o != null && Marshal.IsComObject(o))
            {
                try { Marshal.ReleaseComObject(o); } catch { }
            }
        }

        void SetSite(IOleClientSite site)
        {
            IOleClientSite old;
            lock (m_sync) { old = m_site; m_site = site; }
            if (!object.ReferenceEquals(old, site)) ReleaseCom(old);
        }

        void MarkClosed()
        {
            IAdviseSink viewSink;
            IOleClientSite site;
            lock (m_sync)
            {
                if (m_closed) return;
                m_closed = true;
                viewSink = m_viewAdviseSink;
                m_viewAdviseSink = null;
                site = m_site;
                m_site = null;
            }
            // Notify compound-document sinks that the object is no longer running.
            try { m_oleAdviseHolder.SendOnClose(); } catch { }
            m_oleAdviseHolder.Clear();
            m_dataAdviseHolder.Clear();
            ReleaseCom(viewSink);
            ReleaseCom(site);
            Program.AddActiveObject(-1);
            Program.CheckExitNow();
        }

        // --- IOleObject ---
        public int SetClientSite(IOleClientSite pClientSite) { Program.NoteActivity(); SetSite(pClientSite); return Native.S_OK; }
        public int GetClientSite(out IOleClientSite ppClientSite) { lock (m_sync) ppClientSite = m_site; return Native.S_OK; }
        public int SetHostNames(string szContainerApp, string szContainerObj) { return Native.S_OK; }
        public int Close(uint dwSaveOption)
        {
            EditorWindow.CloseIfOwner(this);
            if ((dwSaveOption & 1 /*OLECLOSE_SAVEIFDIRTY*/) != 0 && m_dirty)
            {
                try { if (m_site != null) m_site.SaveObject(); } catch { }
            }
            MarkClosed();
            return Native.S_OK;
        }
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
            Program.NoteActivity();
            if (pActiveSite != null) SetSite(pActiveSite);
            if (iVerb == Native.OLEIVERB_PRIMARY || iVerb == Native.OLEIVERB_OPEN ||
                iVerb == Native.OLEIVERB_INPLACEACTIVATE || iVerb == Native.OLEIVERB_UIACTIVATE)
            {
                IntPtr ownerHwnd = hwndParent;
                IOleClientSite clientSite;
                lock (m_sync) clientSite = m_site;
                if (ownerHwnd == IntPtr.Zero && clientSite != null)
                {
                    try
                    {
                        IOleInPlaceSite site = (IOleInPlaceSite)clientSite;
                        site.GetWindow(out ownerHwnd);
                    }
                    catch { ownerHwnd = IntPtr.Zero; }
                }
                try { return EditorWindow.Open(this, ownerHwnd) ? Native.S_OK : Native.E_FAIL; }
                catch (Exception ex) { Program.LogWrite("DoVerb open failed: " + ex); return Native.E_FAIL; }
            }
            if (iVerb == Native.OLEIVERB_SHOW) return Native.S_OK;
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
        public int SetExtent(uint dwDrawAspect, ref Native.SIZE psizel)
        {
            lock (m_sync)
            {
                if (dwDrawAspect == Native.DVASPECT_CONTENT && psizel.cx > 0 && psizel.cy > 0)
                {
                    m_extent = psizel;
                    m_extentFromContainer = true;
                }
            }
            return Native.S_OK;
        }
        public int GetExtent(uint dwDrawAspect, out Native.SIZE psizel) { lock (m_sync) psizel = m_extent; return Native.S_OK; }
        public int Advise(IAdviseSink pAdvSink, out uint pdwConnection)
        {
            int hr = m_oleAdviseHolder.Advise(pAdvSink, out pdwConnection);
            Program.LogWrite("IOleObject.Advise hr=0x" + hr.ToString("X8") + " cookie=" + pdwConnection);
            return hr;
        }
        public int Unadvise(uint dwConnection)
        {
            int hr = m_oleAdviseHolder.Unadvise(dwConnection);
            Program.LogWrite("IOleObject.Unadvise hr=0x" + hr.ToString("X8") + " cookie=" + dwConnection);
            return hr;
        }
        public int EnumAdvise(out IntPtr ppenumAdvise)
        {
            // No IEnumSTATDATA is needed by Office/WPS; return no connections.
            ppenumAdvise = IntPtr.Zero;
            return Native.S_FALSE;
        }
        public int GetMiscStatus(uint dwAspect, out uint pdwStatus)
        {
            pdwStatus = Native.OLEMISC_SETCLIENTSITEFIRST | Native.OLEMISC_CANTLINKINSIDE | Native.OLEMISC_RECOMPOSEONRESIZE;
            return Native.S_OK;
        }
        public int SetColorScheme(IntPtr pLogpal) { return Native.S_OK; }

        // --- IPersistStorage ---
        public int GetClassID(out Guid pClassID) { pClassID = Program.CLSID; return Native.S_OK; }
        public int IsDirty() { lock (m_sync) return m_dirty ? Native.S_OK : Native.S_FALSE; }
        public int InitNew(IStorage pStg)
        {
            Program.NoteActivity();
            Guid clsid = Program.CLSID;
            Native.WriteClassStg(pStg, ref clsid);
            lock (m_sync) { OleStorage.SaveTo(pStg, m_data); m_dirty = false; }
            return Native.S_OK;
        }
        public int Load(IStorage pStg)
        {
            Program.NoteActivity();
            DiagramData data = OleStorage.LoadFrom(pStg);
            string svg = IsValidEmf(data.PreviewEmf) ? null : PreviewRenderer.RenderSvg(data.Xml, 15000);
            lock (m_sync)
            {
                m_data = data;
                m_extent = m_data.ExtentHimetric;
                if (IsValidEmf(m_data.PreviewEmf))
                {
                    m_emf = m_data.PreviewEmf;
                    m_wmf = SvgNetPreviewConverter.EmfToWmf(m_emf, Math.Max(1, (int)m_extent.cx * 96 / 2540), Math.Max(1, (int)m_extent.cy * 96 / 2540));
                }
                else RebuildPreview(svg, null);
                m_dirty = false;
            }
            return Native.S_OK;
        }
        public int Save(IStorage pStgSave, int fSameAsLoad)
        {
            Program.NoteActivity();
            Guid clsid = Program.CLSID;
            Native.WriteClassStg(pStgSave, ref clsid);
            lock (m_sync) { OleStorage.SaveTo(pStgSave, m_data); m_dirty = false; }
            return Native.S_OK;
        }
        public int SaveCompleted(IStorage pStgNew) { return Native.S_OK; }
        public int HandsOffStorage() { return Native.S_OK; }

        // --- IPersistFile ---
        public int Load(string pszFileName, uint dwMode)
        {
            try
            {
                string xml = OleStorage.UnwrapDiagramXml(FileDiagramReader.ReadDiagram(pszFileName));
                string svg = PreviewRenderer.RenderSvg(xml, 15000);
                lock (m_sync)
                {
                    m_data.Xml = xml;
                    m_curFile = pszFileName;
                    RebuildPreview(svg, null);
                    m_dirty = false;
                }
                return Native.S_OK;
            }
            catch (Exception ex) { Program.LogWrite("IPersistFile.Load failed: " + ex.Message); return Native.E_FAIL; }
        }
        public int Save(string pszFileName, int fRemember)
        {
            try
            {
                string xml;
                lock (m_sync) xml = m_data.Xml ?? OleStorage.DefaultDiagramXml;
                File.WriteAllText(pszFileName, xml, Encoding.UTF8);
                if (fRemember != 0) m_curFile = pszFileName;
                lock (m_sync) m_dirty = false;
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
            Program.NoteActivity();
            if (dwDrawAspect != Native.DVASPECT_CONTENT) return Native.DV_E_ASPECT;
            if (lprcBounds == IntPtr.Zero || hdcDraw == IntPtr.Zero) return Native.S_OK;
            byte[] emf;
            lock (m_sync) emf = m_emf;
            if (emf == null) return Native.S_OK;
            Native.RECT rc = (Native.RECT)Marshal.PtrToStructure(lprcBounds, typeof(Native.RECT));
            Native.SIZE content;
            lock (m_sync) content = m_contentExtent;
            rc = EditorCanvas.FitInside(rc, content.cx, content.cy);
            IntPtr hemf = Native.SetEnhMetaFileBits((uint)emf.Length, emf);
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
        public int SetAdvise(uint aspects, uint advf, IntPtr pAdvSink)
        {
            IAdviseSink sink = null;
            if (pAdvSink != IntPtr.Zero)
                sink = (IAdviseSink)Marshal.GetObjectForIUnknown(pAdvSink);
            IAdviseSink old;
            lock (m_sync)
            {
                old = m_viewAdviseSink;
                m_viewAdviseSink = sink;
                m_viewAdviseAspect = aspects;
                m_viewAdviseFlags = advf;
            }
            ReleaseCom(old);
            Program.LogWrite("IViewObject2.SetAdvise aspects=" + aspects + " advf=" + advf + " sink=" + (sink != null));
            return Native.S_OK;
        }
        public int GetAdvise(out uint aspects, out uint advf, out IntPtr pAdvSink)
        {
            IAdviseSink sink;
            lock (m_sync) { aspects = m_viewAdviseAspect; advf = m_viewAdviseFlags; sink = m_viewAdviseSink; }
            pAdvSink = sink != null ? Marshal.GetIUnknownForObject(sink) : IntPtr.Zero;
            return Native.S_OK;
        }
        public int GetExtent(uint dwDrawAspect, int lindex, IntPtr ptd, out Native.SIZE psizel) { lock (m_sync) psizel = m_extent; return Native.S_OK; }

        // --- IDataObject ---
        public int GetData(ref Native.FORMATETC f, out Native.STGMEDIUM m)
        {
            Program.NoteActivity();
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
        public int GetCanonicalFormatEtc(ref Native.FORMATETC f, out Native.FORMATETC o) { o = f; return 0x00040170 /*DATA_S_SAMEFORMATETC*/; }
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
            Program.LogWrite("IDataObject.DAdvise cf=" + f.cfFormat + " hr=0x" + hr.ToString("X8") + " conn=" + conn);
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
            return Native.S_FALSE;
        }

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
        public EnumFormatEtcImpl() { }
        EnumFormatEtcImpl(int index) { m_index = index; }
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
        public int Skip(uint celt)
        {
            long next = (long)m_index + celt;
            if (next > m_items.Length) { m_index = m_items.Length; return Native.S_FALSE; }
            m_index = (int)next;
            return Native.S_OK;
        }
        public int Reset() { m_index = 0; return Native.S_OK; }
        public int Clone(out IEnumFORMATETC ppenum) { ppenum = new EnumFormatEtcImpl(m_index); return Native.S_OK; }
    }

    [ComVisible(true), ClassInterface(ClassInterfaceType.None)]
    public sealed class EnumOleVerbImpl : IEnumOLEVERB
    {
        readonly Native.OLEVERB[] m_items = {
            new Native.OLEVERB { iVerb = Native.OLEIVERB_PRIMARY, lpszVerbName = "&Edit", fuFlags = 0, grfAttribs = 0 },
            new Native.OLEVERB { iVerb = Native.OLEIVERB_OPEN, lpszVerbName = "&Open", fuFlags = 0, grfAttribs = 0 }
        };
        int m_index;
        public EnumOleVerbImpl() { }
        EnumOleVerbImpl(int index) { m_index = index; }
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
        public int Skip(uint celt)
        {
            long next = (long)m_index + celt;
            if (next > m_items.Length) { m_index = m_items.Length; return Native.S_FALSE; }
            m_index = (int)next;
            return Native.S_OK;
        }
        public int Reset() { m_index = 0; return Native.S_OK; }
        public int Clone(out IEnumOLEVERB ppenum) { ppenum = new EnumOleVerbImpl(m_index); return Native.S_OK; }
    }
}
