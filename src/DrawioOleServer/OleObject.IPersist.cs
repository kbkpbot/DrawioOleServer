using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;

namespace DrawioOleServer
{
    partial class DrawioOleObject
    {
        // --- IPersistStorage ---
        public int GetClassID(out Guid pClassID) { pClassID = Program.CLSID; return Native.S_OK; }
        public int IsDirty()
        {
            int hr;
            lock (m_sync) hr = m_dirty ? Native.S_OK : Native.S_FALSE;
            Program.LogWrite("IPersistStorage.IsDirty=" + hr);
            return hr;
        }
        public int InitNew(IStorage pStg)
        {
            Program.NoteActivity();
            Program.LogWrite("IPersistStorage.InitNew");
            EnsurePreview();
            SetStorage(pStg);
            Guid clsid = Program.CLSID;
            Native.WriteClassStg(pStg, ref clsid);
            lock (m_sync)
            {
                OleStorage.SaveTo(pStg, m_data);
                m_lastPreviewXml = m_data.Xml;
                m_dirty = false;
                m_storageMode = StorageMode.Normal;
                m_initialized = true;
            }
            return Native.S_OK;
        }
        public int Load(IStorage pStg)
        {
            Program.NoteActivity();
            Program.LogWrite("IPersistStorage.Load #" + GetHashCode());
            SetStorage(pStg);
            DiagramData data = OleStorage.LoadFrom(pStg);
            string svg = IsValidEmf(data.PreviewEmf) ? null : PreviewRenderer.RenderSvg(data.Xml, 15000);
            string hostForCache;
            lock (m_sync)
            {
                hostForCache = m_containerApp;
                m_data = data;
                if (IsValidEmf(m_data.PreviewEmf))
                {
                    try
                    {
                        ApplyLoadedExtent(m_data.ExtentHimetric);
                        m_emf = m_data.PreviewEmf;
                        m_wmf = SvgNetPreviewConverter.EmfToWmf(m_emf,
                            Math.Max(1, (int)m_extent.cx * 96 / 2540),
                            Math.Max(1, (int)m_extent.cy * 96 / 2540));
                    }
                    catch (Exception ex)
                    {
                        Program.LogWrite("Cached EMF conversion failed, regenerating via draw.io: " + ex.Message);
                        RebuildPreview(PreviewRenderer.RenderSvg(m_data.Xml, 15000), null);
                    }
                }
                else RebuildPreview(svg, null);
                m_lastPreviewXml = m_data.Xml;
                m_dirty = false;
                m_storageMode = StorageMode.Normal;
                m_initialized = true;
            }
            RememberWordData(data, hostForCache);
            return Native.S_OK;
        }
        public int Save(IStorage pStgSave, int fSameAsLoad)
        {
            Program.NoteActivity();
            Program.LogWrite("IPersistStorage.Save fSameAsLoad=" + fSameAsLoad);
            EnsurePreview();
            Guid clsid = Program.CLSID;
            // WriteClassStg is idempotent and keeps direct Save callers working (OleSave
            // usually writes the CLSID); Save must not call IStorage::Commit and enters
            // NoScribble mode until SaveCompleted.
            Native.WriteClassStg(pStgSave, ref clsid);
            lock (m_sync) { OleStorage.SaveTo(pStgSave, m_data); m_dirty = false; m_storageMode = StorageMode.NoScribble; }
            return Native.S_OK;
        }
        public int SaveCompleted(IStorage pStgNew)
        {
            Program.LogWrite("IPersistStorage.SaveCompleted stg=" + (pStgNew != null));
            if (pStgNew != null) SetStorage(pStgNew);
            lock (m_sync) m_storageMode = m_stg != null ? StorageMode.Normal : StorageMode.HandsOff;
            return Native.S_OK;
        }
        public int HandsOffStorage()
        {
            Program.LogWrite("IPersistStorage.HandsOffStorage");
            ReleaseStorage();
            lock (m_sync) m_storageMode = StorageMode.HandsOff;
            return Native.S_OK;
        }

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
                    m_lastPreviewXml = m_data.Xml;
                    m_dirty = false;
                    m_initialized = true;
                }
                return Native.S_OK;
            }
            catch (Exception ex) { Program.LogWrite("IPersistFile.Load failed: " + ex.Message); return Native.E_FAIL; }
        }
        public int Save(string pszFileName, int fRemember)
        {
            try
            {
                string target = pszFileName;
                if (string.IsNullOrEmpty(target))
                {
                    // objidl.h: Save(NULL, TRUE) saves to the current file bound by Load or
                    // SaveCompleted; NULL with fRemember=FALSE has no valid target.
                    if (fRemember == 0) return Native.E_INVALIDARG;
                    lock (m_sync) target = m_curFile;
                    if (string.IsNullOrEmpty(target)) return Native.E_INVALIDARG;
                }
                string xml;
                lock (m_sync) xml = m_data.Xml ?? OleStorage.DefaultDiagramXml;
                File.WriteAllText(target, xml, Encoding.UTF8);
                lock (m_sync)
                {
                    if (fRemember != 0) m_curFile = target;
                    m_dirty = false;
                }
                return Native.S_OK;
            }
            catch (Exception ex) { Program.LogWrite("IPersistFile.Save failed: " + ex.Message); return Native.E_FAIL; }
        }
        public int SaveCompleted(string pszFileName)
        {
            // objidl.h: the current file is also updated by SaveCompleted after a Save As.
            lock (m_sync) if (!string.IsNullOrEmpty(pszFileName)) m_curFile = pszFileName;
            return Native.S_OK;
        }
        public int GetCurFile(out IntPtr ppszFileName)
        {
            // objidl.h: S_FALSE with the default Save As prompt when no file is bound;
            // E_FAIL with NULL only on error. The string is CoTaskMem-allocated.
            lock (m_sync)
            {
                ppszFileName = Marshal.StringToCoTaskMemUni(m_curFile ?? "*.drawio");
                return m_curFile == null ? Native.S_FALSE : Native.S_OK;
            }
        }

    }
}
