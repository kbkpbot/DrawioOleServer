using System;
using System.Runtime.InteropServices;

namespace DrawioOleServer
{
    partial class DrawioOleObject
    {
        // --- IViewObject2 ---
        public int Draw(uint dwDrawAspect, int lindex, IntPtr pvAspect, IntPtr ptd, IntPtr hdcTargetDev, IntPtr hdcDraw, IntPtr lprcBounds, IntPtr lprcWBounds, IntPtr pfnContinue, UIntPtr dwContinue)
        {
            Program.NoteActivity();
            Program.LogWrite("IViewObject.Draw aspect=" + dwDrawAspect + " ptd=" + (ptd != IntPtr.Zero) +
                " bounds=" + (lprcBounds != IntPtr.Zero));
            EnsurePreview();
            if (dwDrawAspect != Native.DVASPECT_CONTENT) return Native.DV_E_ASPECT;
            if (lindex != -1) return Native.DV_E_LINDEX;
            // IViewObject::Draw (oleidl.h): NULL lprcBounds is legal only for windowless
            // in-place active objects. This server is a windowed object, so NULL bounds or
            // NULL hdcDraw must fail with E_INVALIDARG.
            if (pvAspect != IntPtr.Zero || hdcDraw == IntPtr.Zero || lprcBounds == IntPtr.Zero)
                return Native.E_INVALIDARG;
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
            Program.LogWrite("IViewObject.Draw done");
            return Native.S_OK;
        }
        public int GetColorSet(uint a, int b, IntPtr c, IntPtr d, IntPtr e, out IntPtr p) { p = IntPtr.Zero; return Native.E_NOTIMPL; }
        public int Freeze(uint a, int b, IntPtr c, out uint p) { p = 0; return Native.E_NOTIMPL; }
        // Freeze is not implemented, so no drawing is ever frozen; oleidl.h specifies
        // OLE_E_NOCONNECTION when Unfreeze is called on an unfrozen object.
        public int Unfreeze(uint a) { return Native.OLE_E_NOCONNECTION; }
        public int SetAdvise(uint aspects, uint advf, IntPtr pAdvSink)
        {
            // DVASPECT is a bitmask; only content rendering is supported. A NULL pAdvSink
            // deletes the existing connection (callers may pass aspects == 0 for that).
            if (pAdvSink != IntPtr.Zero && (aspects & Native.DVASPECT_CONTENT) == 0) return Native.DV_E_ASPECT;
            // ADVF_NODATA and ADVF_DATAONSTOP are invalid for view advisory connections.
            if ((advf & (Native.ADVF_NODATA | Native.ADVF_DATAONSTOP)) != 0) return Native.E_INVALIDARG;
            IAdviseSink sink = pAdvSink != IntPtr.Zero
                ? (IAdviseSink)Marshal.GetObjectForIUnknown(pAdvSink) : null;
            IAdviseSink old;
            lock (m_sync)
            {
                old = m_viewAdviseSink;
                // Keep ADVF_ONLYONCE sinks too: the first (and only) notification may be a
                // later view change, not just the immediate ADVF_PRIMEFIRST callback.
                m_viewAdviseSink = sink;
                m_viewAdviseAspect = sink != null ? aspects : 0;
                m_viewAdviseFlags = sink != null ? advf : 0;
            }
            ReleaseCom(old);
            if (sink != null && (advf & Native.ADVF_PRIMEFIRST) != 0)
            {
                try { sink.OnViewChange(aspects, -1); }
                catch (Exception ex) { Program.LogWrite("Prime OnViewChange failed: " + ex.Message); }
                if ((advf & Native.ADVF_ONLYONCE) != 0)
                {
                    // ADVF_ONLYONCE: the connection is destroyed after the first notification.
                    IAdviseSink pending;
                    lock (m_sync)
                    {
                        pending = object.ReferenceEquals(m_viewAdviseSink, sink) ? m_viewAdviseSink : null;
                        if (pending != null) { m_viewAdviseSink = null; m_viewAdviseAspect = 0; m_viewAdviseFlags = 0; }
                    }
                    ReleaseCom(pending);
                }
            }
            Program.LogWrite("IViewObject2.SetAdvise aspects=" + aspects + " advf=" + advf + " sink=" + (sink != null));
            return Native.S_OK;
        }
        public int GetAdvise(IntPtr pAspects, IntPtr pAdvf, IntPtr ppAdvSink)
        {
            IAdviseSink sink;
            uint aspects, advf;
            lock (m_sync) { aspects = m_viewAdviseAspect; advf = m_viewAdviseFlags; sink = m_viewAdviseSink; }
            // oleidl.h: pAspects, pAdvf and ppAdvSink may each be NULL when the caller does
            // not want that value. Writing through a NULL out pointer would crash the server.
            if (pAspects != IntPtr.Zero) Marshal.WriteInt32(pAspects, (int)aspects);
            if (pAdvf != IntPtr.Zero) Marshal.WriteInt32(pAdvf, unchecked((int)advf));
            if (ppAdvSink != IntPtr.Zero)
                Marshal.WriteIntPtr(ppAdvSink, sink != null ? Marshal.GetIUnknownForObject(sink) : IntPtr.Zero);
            return Native.S_OK;
        }
        public int GetExtent(uint dwDrawAspect, int lindex, IntPtr ptd, out Native.SIZE psizel)
        {
            if (dwDrawAspect != Native.DVASPECT_CONTENT) { psizel = new Native.SIZE(); return Native.DV_E_ASPECT; }
            lock (m_sync) psizel = m_extent;
            Program.LogWrite("IViewObject.GetExtent " + psizel.cx + "x" + psizel.cy);
            return Native.S_OK;
        }

    }
}
