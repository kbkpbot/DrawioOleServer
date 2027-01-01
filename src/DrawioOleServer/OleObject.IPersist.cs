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
            lock (m_sync) { OleStorage.SaveTo(pStg, m_data); m_dirty = false; }
            return Native.S_OK;
        }
        public int Load(IStorage pStg)
        {
            Program.NoteActivity();
            Program.LogWrite("IPersistStorage.Load");
            SetStorage(pStg);
            DiagramData data = OleStorage.LoadFrom(pStg);
            string svg = IsValidEmf(data.PreviewEmf) ? null : PreviewRenderer.RenderSvg(data.Xml, 15000);
            lock (m_sync)
            {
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
                m_dirty = false;
            }
            return Native.S_OK;
        }
        public int Save(IStorage pStgSave, int fSameAsLoad)
        {
            Program.NoteActivity();
            Program.LogWrite("IPersistStorage.Save fSameAsLoad=" + fSameAsLoad);
            EnsurePreview();
            Guid clsid = Program.CLSID;
            Native.WriteClassStg(pStgSave, ref clsid);
            lock (m_sync) { OleStorage.SaveTo(pStgSave, m_data); m_dirty = false; }
            return Native.S_OK;
        }
        public int SaveCompleted(IStorage pStgNew)
        {
            Program.LogWrite("IPersistStorage.SaveCompleted stg=" + (pStgNew != null));
            if (pStgNew != null) SetStorage(pStgNew);
            return Native.S_OK;
        }
        public int HandsOffStorage()
        {
            Program.LogWrite("IPersistStorage.HandsOffStorage");
            ReleaseStorage();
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
                lock (m_sync)
                {
                    if (fRemember != 0) m_curFile = pszFileName;
                    m_dirty = false;
                }
                return Native.S_OK;
            }
            catch (Exception ex) { Program.LogWrite("IPersistFile.Save failed: " + ex.Message); return Native.E_FAIL; }
        }
        public int SaveCompleted(string pszFileName) { return Native.S_OK; }
        public int GetCurFile(out IntPtr ppszFileName)
        {
            lock (m_sync)
            {
                ppszFileName = m_curFile == null ? IntPtr.Zero : Marshal.StringToCoTaskMemUni(m_curFile);
                return m_curFile == null ? Native.E_FAIL : Native.S_OK;
            }
        }

    }
}
