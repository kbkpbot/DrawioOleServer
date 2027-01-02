using System;
using System.Runtime.InteropServices;

namespace DrawioOleServer
{
    [ComVisible(true), ClassInterface(ClassInterfaceType.None),
     Guid("9C4A6E10-3B7D-4F25-8A91-2E6D5B8C0F13")]
    partial class DrawioOleObject : IOleObject, IPersistStorage, IPersistFile,
        IViewObject2, IDataObject, IOleInPlaceObject, IOleInPlaceActiveObject
    {
        // objidl.h IPersistStorage state machine: after Save the object enters NoScribble
        // and must not write to its storage until SaveCompleted returns it to Normal.
        internal enum StorageMode { Normal, NoScribble, HandsOff }

        // Word's default OLE handler can activate a freshly created server object via DoVerb
        // without calling IPersistStorage::Load on that new instance when the local server is
        // already running. Keep the last loaded/edited diagram for Word so the activation
        // instance can recover the document's diagram instead of opening the default template.
        static readonly object s_cacheLock = new object();
        static DiagramData s_wordCache;
        bool m_initialized;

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
        string m_containerApp;
        IStorage m_stg;
        StorageMode m_storageMode = StorageMode.HandsOff;
        string m_lastPreviewXml;
        bool m_notifyPending;
        bool m_layoutPending;
        bool m_previewReady;

        public DrawioOleObject()
        {
            PreviewSelfCheck.VerifyDependencies();
            Program.NoteActivity();
            m_data = new DiagramData {
                Xml = OleStorage.DefaultDiagramXml,
                PreviewPng = new byte[0],
                ExtentHimetric = m_extent,
                ModifiedUtc = DateTime.UtcNow
            };
            // Never initialize WebView2 inside IClassFactory::CreateInstance: Word imposes a
            // tight activation timeout and retries CoCreateInstance if the factory is slow.
            m_lastPreviewXml = m_data.Xml;
            Program.LogWrite("DrawioOleObject ctor#" + GetHashCode());
        }

        // Lazily produce the draw.io-exported vector preview on first data/draw/save request.
        void EnsurePreview()
        {
            lock (m_sync) if (m_previewReady) return;
            string xml;
            lock (m_sync) xml = m_data.Xml ?? OleStorage.DefaultDiagramXml;
            string svg = PreviewRenderer.RenderSvg(xml, 15000);
            lock (m_sync)
            {
                if (m_previewReady) return;
                if (!string.IsNullOrWhiteSpace(svg)) RebuildPreview(svg, null);
                m_previewReady = true;
            }
        }

        public string DiagramXml { get { lock (m_sync) return m_data.Xml; } }
        public byte[] VectorPreviewEmf { get { lock (m_sync) return m_emf; } }
        public byte[] MetafilePictWmf { get { lock (m_sync) return m_wmf; } }
        public Native.SIZE ContentExtent { get { lock (m_sync) return m_contentExtent; } }
        internal StorageMode CurrentStorageMode { get { lock (m_sync) return m_storageMode; } }

        static DiagramData CloneData(DiagramData d)
        {
            return new DiagramData {
                Xml = d.Xml, PreviewEmf = d.PreviewEmf, PreviewPng = d.PreviewPng,
                ExtentHimetric = d.ExtentHimetric, ModifiedUtc = d.ModifiedUtc
            };
        }

        internal static void RememberWordData(DiagramData data, string containerApp)
        {
            if (data == null || string.IsNullOrEmpty(data.Xml) ||
                data.Xml == OleStorage.DefaultDiagramXml ||
                containerApp == null || containerApp.IndexOf("Word", StringComparison.OrdinalIgnoreCase) < 0)
                return;
            lock (s_cacheLock) s_wordCache = CloneData(data);
        }

        // Word activation instance recovery: only applies to an object that never received
        // InitNew/Load and belongs to Word, so PowerPoint/WPS/other hosts are unaffected.
        void RestoreWordActivationData()
        {
            DiagramData cached;
            lock (s_cacheLock) cached = s_wordCache;
            if (cached == null) return;
            lock (m_sync)
            {
                if (m_initialized) return;
                if (m_containerApp == null || m_containerApp.IndexOf("Word", StringComparison.OrdinalIgnoreCase) < 0)
                    return;
                m_data = CloneData(cached);
                m_lastPreviewXml = m_data.Xml;
                m_initialized = true;
                m_dirty = false;
                ApplyLoadedExtent(m_data.ExtentHimetric);
            }
            string svg = PreviewRenderer.RenderSvg(cached.Xml, 15000);
            if (!string.IsNullOrWhiteSpace(svg))
                lock (m_sync) RebuildPreview(svg, null, false);
            Program.LogWrite("Restored Word activation data xml=" +
                (cached.Xml == null ? 0 : cached.Xml.Length) + " #" + GetHashCode());
        }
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

        void ApplyLoadedExtent(Native.SIZE extent)
        {
            m_contentExtent = extent;
            m_extent = extent;
            m_data.ExtentHimetric = extent;
            m_extentFromContainer = false;
            m_layoutPending = false;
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
                RebuildPreview(svg, null, false);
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

        void RebuildPreview(string svg, byte[] png, bool updateExtent = true)
        {
            if (png != null) m_data.PreviewPng = png;
            if (string.IsNullOrWhiteSpace(svg))
            {
                Program.LogWrite("RebuildPreview: draw.io SVG unavailable, keeping existing preview");
                return;
            }
            PreviewResult r = m_preview.Convert(svg, m_data.PreviewPng, m_extent);
            if (updateExtent && r.WidthPx > 0 && r.HeightPx > 0)
                ApplyContentExtent(EditorCanvas.ExtentFromBoundsPx(r.WidthPx, r.HeightPx));
            m_data.PreviewEmf = r.Emf;
            m_emf = r.Emf;
            m_wmf = r.Wmf;
            m_previewReady = true;
        }

        // MSDN IOleClientSite::OnShowWindow: notify container when the embedded object's
        // window becomes visible/invisible (running vs loaded state). Word uses this to
        // manage its OLE cache and undo stack; omitting it leaves Word in a stale state.
        internal void SetStorage(IStorage stg)
        {
            IStorage old;
            lock (m_sync) { old = m_stg; m_stg = stg; }
            if (old != null && !object.ReferenceEquals(old, stg))
            {
                try { Marshal.ReleaseComObject(old); } catch { }
            }
        }

        internal void ReleaseStorage() { SetStorage(null); }

        // Word's SaveObject can complete without calling IPersistStorage::Save when the
        // object was switched to HandsOff mode during activation. Writing directly into
        // the container-provided IStorage keeps the embedded CFB in sync with edits.
        internal void SaveStorageNow()
        {
            IStorage stg;
            DiagramData data;
            StorageMode mode;
            lock (m_sync) { stg = m_stg; data = m_data; mode = m_storageMode; }
            if (stg == null || mode != StorageMode.Normal)
            {
                Program.LogWrite("SaveStorageNow: skipped mode=" + mode + " stg=" + (stg != null));
                return;
            }
            try
            {
                OleStorage.SaveTo(stg, data);
                Program.LogWrite("SaveStorageNow: wrote " + (data.Xml == null ? 0 : data.Xml.Length) + " chars");
            }
            catch (Exception ex) { Program.LogWrite("SaveStorageNow failed: " + ex.Message); }
        }

        // Ask the container to persist the object while it is still running/active.
        // Calling this after WM_DESTROY can be a no-op in Word's OLE default handler.
        internal void SaveToContainerNow()
        {
            SaveStorageNow();
            IOleClientSite site;
            lock (m_sync) site = m_site;
            if (site == null) return;
            try
            {
                int hr = site.SaveObject();
                Program.LogWrite("SaveToContainerNow hr=0x" + hr.ToString("X8"));
            }
            catch (Exception ex) { Program.LogWrite("SaveToContainerNow failed: " + ex.Message); }
        }

        bool m_shown;

        internal void NotifyShowWindow(bool show)
        {
            IOleClientSite site;
            lock (m_sync) site = m_site;
            if (site == null) return;
            try
            {
                int hr = site.OnShowWindow(show ? 1 : 0);
                lock (m_sync) m_shown = show;
                Program.LogWrite("OnShowWindow(" + show + ") hr=0x" + hr.ToString("X8"));
            }
            catch (Exception ex) { Program.LogWrite("OnShowWindow(" + show + ") failed: " + ex.Message); }
        }

        // Notify the container that the object's window is hidden before closing.
        // Only needed for an object the container has actually been told is shown.
        internal void HideIfShown()
        {
            bool shown;
            lock (m_sync) shown = m_shown;
            if (shown) NotifyShowWindow(false);
        }

        internal bool IsWordContainer()
        {
            lock (m_sync)
                return m_containerApp != null &&
                    m_containerApp.IndexOf("Word", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        internal void OnEditorClosed()
        {
            if (EditorWindow.IsOpen(this)) return;
            if (IsWordContainer()) return;
            // Some close paths (discard/unchanged/export failure) never reach NotifyChanged;
            // hide the object here so WPS leaves its active placeholder and redraws the preview.
            HideIfShown();
            Program.LogWrite("OnEditorClosed: SendOnClose #" + GetHashCode());
            try { m_oleAdviseHolder.SendOnClose(); }
            catch (Exception ex) { Program.LogWrite("OnEditorClosed SendOnClose failed: " + ex.Message); }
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
                // Keep the container's current extent on edits: changing the OLE extent during
                // an edit save makes Word prompt an irreversible layout warning on SaveObject.
                RebuildPreview(svg, png, false);
                m_data.ExtentHimetric = m_extent;
                m_data.ModifiedUtc = DateTime.UtcNow;
                m_dirty = true;
                m_initialized = true;
                m_lastPreviewXml = m_data.Xml;
                m_notifyPending = !notify;
            }
            RememberWordData(m_data, m_containerApp);
            Program.LogWrite("ApplyEditorResult notify=" + notify + " xml=" +
                (m_data.Xml == null ? 0 : m_data.Xml.Length));
            if (notify) NotifyChanged();
            else SaveToContainerNow(); // Save & Exit: persist while object is still running
        }

        void NotifyChanged()
        {
            IAdviseSink viewSink;
            uint viewAdvf;
            IOleClientSite site;
            bool layoutPending;
            lock (m_sync)
            {
                viewSink = m_viewAdviseSink;
                viewAdvf = m_viewAdviseFlags;
                if (viewSink != null && (viewAdvf & Native.ADVF_ONLYONCE) != 0)
                {
                    m_viewAdviseSink = null;
                    m_viewAdviseAspect = 0;
                    m_viewAdviseFlags = 0;
                }
                site = m_site;
                layoutPending = m_layoutPending;
                m_layoutPending = false;
            }
            Program.LogWrite("NotifyChanged: viewSink=" + (viewSink != null) +
                " site=" + (site != null) + " layout=" + layoutPending);

            // Standard OLE notification flow (MSDN / DsoFramer):
            // 1) IDataAdviseHolder::SendOnDataChange pulls IDataObject::GetData(CF_METAFILEPICT)
            //    for each data sink, refreshing the default handler's cached presentation.
            NotifyWithRetry(() => m_dataAdviseHolder.SendOnDataChange((IDataObject)this), "SendOnDataChange");
            // 2) IViewObject2 view sink gets OnViewChange to redraw its viewport.
            if (viewSink != null)
            {
                NotifyWithRetry(() => viewSink.OnViewChange(Native.DVASPECT_CONTENT, -1), "OnViewChange");
                if ((viewAdvf & Native.ADVF_ONLYONCE) != 0) ReleaseCom(viewSink);
            }
            // 3) IOleClientSite::SaveObject persists data + cached presentation, followed
            //    by IOleAdviseHolder::SendOnSave (per MSDN SendOnSave documentation).
            if (site != null) NotifyWithRetry(() => site.SaveObject(), "SaveObject");
            NotifyWithRetry(() => m_oleAdviseHolder.SendOnSave(), "SendOnSave");
            if (layoutPending && site != null)
                NotifyWithRetry(() => site.RequestNewObjectLayout(), "RequestNewObjectLayout");
            // Word treats OnShowWindow(false)/OnClose here as a request to reload the
            // object from its container storage on the next activation, which makes it
            // skip IPersistStorage::Save and write an empty oleObject*.bin; keep Word's
            // object visible. WPS (and other containers) need OnShowWindow(false) to
            // leave the active/editing placeholder state and redraw the cached preview.
            if (!IsWordContainer()) HideIfShown();
        }

        // Word's OLE message filter rejects cross-apartment callbacks while it is busy
        // (e.g. saving the host document right as the editor closes). Retry transient
        // RPC_E_CALL_REJECTED / RPC_E_SERVERCALL_RETRYLATER instead of dropping the
        // notification, which would leave the cached preview stale or fail the host save.
        const int RPC_E_CALL_REJECTED = unchecked((int)0x80010001);
        const int RPC_E_SERVERCALL_RETRYLATER = unchecked((int)0x8001010A);

        static void NotifyWithRetry(Action action, string name)
        {
            for (int i = 0; i < 8; i++)
            {
                try
                {
                    Program.LogWrite("Notify: " + name + (i > 0 ? " retry=" + i : ""));
                    action();
                    Program.LogWrite("Notify: " + name + " done");
                    return;
                }
                catch (COMException ex)
                {
                    if (ex.ErrorCode != RPC_E_CALL_REJECTED && ex.ErrorCode != RPC_E_SERVERCALL_RETRYLATER)
                    {
                        Program.LogWrite(name + " failed: " + ex.Message);
                        return;
                    }
                    if (i == 7) { Program.LogWrite(name + " failed after retries: " + ex.Message); return; }
                    System.Threading.Thread.Sleep(80);
                }
                catch (Exception ex) { Program.LogWrite(name + " failed: " + ex.Message); return; }
            }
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
            Program.CheckExitNow();
        }

    }
}
