using System;
using System.Runtime.InteropServices;

namespace DrawioOleServer
{
    partial class DrawioOleObject
    {
        // --- IOleObject ---
        public int SetClientSite(IOleClientSite pClientSite)
        {
            Program.NoteActivity();
            Program.LogWrite("SetClientSite#" + GetHashCode() + " site=" + (pClientSite != null));
            SetSite(pClientSite);
            return Native.S_OK;
        }
        public int GetClientSite(out IOleClientSite ppClientSite) { lock (m_sync) ppClientSite = m_site; return Native.S_OK; }
        public int SetHostNames(string szContainerApp, string szContainerObj)
        {
            DiagramData data;
            lock (m_sync) { m_containerApp = szContainerApp ?? ""; data = m_data; }
            RememberWordData(data, m_containerApp);
            Program.LogWrite("SetHostNames app=" + szContainerApp + " obj=" + szContainerObj);
            return Native.S_OK;
        }
        public int Close(uint dwSaveOption)
        {
            Program.LogWrite("IOleObject.Close dwSaveOption=" + dwSaveOption);
            EditorWindow.CloseIfOwner(this);
            bool dirty;
            IOleClientSite site;
            lock (m_sync) { dirty = m_dirty; site = m_site; }
            // oleidl.h: OLECLOSE_SAVEIFDIRTY = 0, OLECLOSE_NOSAVE = 1, OLECLOSE_PROMPTSAVE = 2.
            // It is an enum, not a bitmask; the old (dwSaveOption & 1) test never saved on the
            // common OLECLOSE_SAVEIFDIRTY == 0 path.
            bool shouldSave = dirty && (dwSaveOption == 0 || dwSaveOption == 2);
            if (shouldSave)
            {
                try { if (site != null) site.SaveObject(); } catch { }
            }
            HideIfShown();
            MarkClosed();
            return Native.S_OK;
        }
        public int SetMoniker(uint dwWhichMoniker, IntPtr pmk) { return Native.S_OK; }
        public int GetMoniker(uint dwAssign, uint dwWhichMoniker, out IntPtr ppmk)
        {
            ppmk = IntPtr.Zero;
            // OLEGETMONIKER_ONLYIFTHERE (1): S_OK with NULL means no moniker exists.
            return dwAssign == 1 ? Native.S_OK : Native.MK_E_UNAVAILABLE;
        }
        public int InitFromData(IntPtr pDataObject, int fCreation, uint dwReserved) { return Native.E_NOTIMPL; }
        // oleidl.h: GetClipboardData returns IDataObject**, not IUnknown**. Returning the
        // IUnknown vtable would make an out-of-proc caller invoke IOleObject methods through
        // IDataObject's vtable slots.
        public int GetClipboardData(uint dwReserved, out IDataObject ppDataObject)
        {
            ppDataObject = (IDataObject)this;
            return Native.S_OK;
        }

        public int DoVerb(int iVerb, IntPtr lpmsg, IOleClientSite pActiveSite, int lindex, IntPtr hwndParent, IntPtr lprcPosRect)
        {
            Program.LogWrite("DoVerb " + iVerb + " #" + GetHashCode() + " xmlLen=" + (m_data.Xml == null ? 0 : m_data.Xml.Length));
            Program.NoteActivity();
            if (pActiveSite != null) SetSite(pActiveSite);
            if (iVerb == Native.OLEIVERB_PRIMARY || iVerb == Native.OLEIVERB_OPEN ||
                iVerb == Native.OLEIVERB_CUSTOM_OPEN ||
                iVerb == Native.OLEIVERB_INPLACEACTIVATE || iVerb == Native.OLEIVERB_UIACTIVATE)
            {
                IntPtr ownerHwnd = hwndParent;
                IOleClientSite clientSite;
                lock (m_sync) clientSite = m_site;
                RestoreWordActivationData();
                if (ownerHwnd == IntPtr.Zero && clientSite != null)
                {
                    IOleInPlaceSite site = clientSite as IOleInPlaceSite;
                    if (site != null)
                    {
                        try { site.GetWindow(out ownerHwnd); }
                        catch { ownerHwnd = IntPtr.Zero; }
                    }
                }
                try
                {
                    bool opened = EditorWindow.Open(this, ownerHwnd);
                    if (opened) NotifyShowWindow(true);
                    return opened ? Native.S_OK : Native.E_FAIL;
                }
                catch (Exception ex) { Program.LogWrite("DoVerb open failed: " + ex); return Native.E_FAIL; }
            }
            if (iVerb == Native.OLEIVERB_SHOW) return Native.S_OK;
            if (iVerb == Native.OLEIVERB_HIDE) { EditorWindow.CloseIfOwner(this); return Native.S_OK; }
            return Native.E_NOTIMPL;
        }

        public int EnumVerbs(out IEnumOLEVERB ppEnumOleVerb) { ppEnumOleVerb = new EnumOleVerbImpl(); return Native.S_OK; }
        public int Update() { return Native.S_OK; }
        public int IsUpToDate()
        {
            int hr;
            lock (m_sync) hr = m_dirty ? Native.S_FALSE : Native.S_OK;
            Program.LogWrite("IOleObject.IsUpToDate=" + hr);
            return hr;
        }

        public int GetUserClassID(out Guid pClsid) { pClsid = Program.CLSID; return Native.S_OK; }
        public int GetUserType(uint dwFormOfType, out IntPtr pszUserType)
        {
            // USERCLASSTYPE enum (oleidl.h); the returned string must be CoTaskMem-allocated
            // because the caller frees it with IMalloc::Free.
            string name;
            switch (dwFormOfType)
            {
                case Native.USERCLASSTYPE_FULL: name = "Draw.io Diagram"; break;
                case Native.USERCLASSTYPE_SHORT: name = "Draw.io"; break;
                case Native.USERCLASSTYPE_APPNAME: name = "DrawioOleServer"; break;
                default:
                    pszUserType = IntPtr.Zero;
                    return Native.E_INVALIDARG;
            }
            pszUserType = Marshal.StringToCoTaskMemUni(name);
            return Native.S_OK;
        }
        public int SetExtent(uint dwDrawAspect, ref Native.SIZE psizel)
        {
            Program.LogWrite("IOleObject.SetExtent aspect=" + dwDrawAspect + " " + psizel.cx + "x" + psizel.cy);
            if (dwDrawAspect != Native.DVASPECT_CONTENT) return Native.E_INVALIDARG;
            lock (m_sync)
            {
                if (psizel.cx > 0 && psizel.cy > 0)
                {
                    m_extent = psizel;
                    m_extentFromContainer = true;
                }
            }
            return Native.S_OK;
        }
        public int GetExtent(uint dwDrawAspect, out Native.SIZE psizel)
        {
            // oleidl.h: IOleObject::GetExtent returns E_INVALIDARG for an invalid aspect.
            if (dwDrawAspect != Native.DVASPECT_CONTENT) { psizel = new Native.SIZE(); return Native.E_INVALIDARG; }
            lock (m_sync) psizel = m_extent;
            Program.LogWrite("IOleObject.GetExtent " + psizel.cx + "x" + psizel.cy);
            return Native.S_OK;
        }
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
            ppenumAdvise = IntPtr.Zero;
            return Native.OLE_E_ADVISENOTSUPPORTED;
        }
        public int GetMiscStatus(uint dwAspect, out uint pdwStatus)
        {
            // oleidl.h: DV_E_DVASPECT for an unsupported aspect (MiscStatus is only
            // registered for DVASPECT_CONTENT == 1 in scripts/register.ps1).
            if (dwAspect != Native.DVASPECT_CONTENT) { pdwStatus = 0; return Native.DV_E_ASPECT; }
            // Keep in sync with MiscStatus\1 in scripts/register.ps1 (655376).
            pdwStatus = Native.OLEMISC_SETCLIENTSITEFIRST | Native.OLEMISC_IGNOREACTIVATEWHENVISIBLE |
                Native.OLEMISC_CANTLINKINSIDE;
            return Native.S_OK;
        }
        public int SetColorScheme(IntPtr pLogpal) { return Native.S_OK; }

    }
}
