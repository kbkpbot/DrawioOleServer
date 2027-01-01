using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;

namespace DrawioOleServer
{
    // Managed implementations of the OLE advise-holder semantics (MSDN / Inside OLE 2 /
    // DsoFramer). OLE's CreateOleAdviseHolder returns an STA-affine COM object whose proxy
    // fails QI for IOleAdviseHolder when called from the local server's MTA RPC thread,
    // so we keep the exact notification protocol without the apartment boundary.
    sealed class OleAdviseHolder
    {
        readonly Dictionary<uint, Entry> m_entries = new Dictionary<uint, Entry>();
        uint m_next = 1;

        sealed class Entry { public IAdviseSink Sink; }

        public int Advise(IAdviseSink sink, out uint cookie)
        {
            cookie = 0;
            if (sink == null) return Native.E_INVALIDARG;
            lock (m_entries)
            {
                cookie = m_next++;
                m_entries[cookie] = new Entry { Sink = sink };
            }
            return Native.S_OK;
        }

        public int Unadvise(uint cookie)
        {
            Entry entry;
            lock (m_entries)
            {
                if (!m_entries.TryGetValue(cookie, out entry)) return Native.OLE_E_NOCONNECTION;
                m_entries.Remove(cookie);
            }
            Release(entry);
            return Native.S_OK;
        }

        public void SendOnSave() { Notify(s => s.OnSave()); }
        public void SendOnClose() { Notify(s => s.OnClose()); }

        void Notify(Action<IAdviseSink> action)
        {
            Entry[] snapshot;
            lock (m_entries)
            {
                snapshot = new Entry[m_entries.Count];
                m_entries.Values.CopyTo(snapshot, 0);
            }
            foreach (Entry e in snapshot)
            {
                try { action(e.Sink); }
                catch (Exception ex) { Program.LogWrite("OleAdviseHolder notify failed: " + ex.Message); }
            }
        }

        public void Clear()
        {
            Entry[] snapshot;
            lock (m_entries)
            {
                snapshot = new Entry[m_entries.Count];
                m_entries.Values.CopyTo(snapshot, 0);
                m_entries.Clear();
            }
            foreach (Entry e in snapshot) Release(e);
        }

        static void Release(Entry e)
        {
            if (e != null && e.Sink != null && Marshal.IsComObject(e.Sink))
            {
                try { Marshal.ReleaseComObject(e.Sink); } catch { }
            }
        }
    }

    sealed class DataAdviseHolder
    {
        readonly Dictionary<uint, Entry> m_entries = new Dictionary<uint, Entry>();
        uint m_next = 1;

        sealed class Entry
        {
            public Native.FORMATETC Fmt;
            public uint Advf;
            public IAdviseSink Sink;
        }

        public int Advise(IDataObject owner, ref Native.FORMATETC fmt, uint advf,
            IAdviseSink sink, out uint cookie)
        {
            cookie = 0;
            if (sink == null) return Native.E_INVALIDARG;
            if (fmt.lindex != -1) return Native.DV_E_LINDEX;
            // pformatetc is an [in] parameter: its ptd (DVTARGETDEVICE*) only lives for the
            // duration of this call. Storing it would make a later OnDataChange marshal a
            // dangling pointer through RPC (heap corruption in rpcrt4!NdrOleFree).
            Native.FORMATETC stored = fmt;
            stored.ptd = IntPtr.Zero;
            lock (m_entries)
            {
                cookie = m_next++;
                m_entries[cookie] = new Entry { Fmt = stored, Advf = advf, Sink = sink };
            }
            // Defer PRIMEFIRST delivery off the RPC call stack: Word's IAdviseSink::OnDataChange
            // can re-enter OLE while DAdvise is still executing and reject nested calls.
            if ((advf & Native.ADVF_PRIMEFIRST) != 0)
            {
                uint c = cookie;
                Program.PostSta(() => SendOne(c, owner));
            }
            return Native.S_OK;
        }

        public int Unadvise(uint cookie)
        {
            Entry entry;
            lock (m_entries)
            {
                if (!m_entries.TryGetValue(cookie, out entry)) return Native.OLE_E_NOCONNECTION;
                m_entries.Remove(cookie);
            }
            Release(entry);
            return Native.S_OK;
        }

        // Mirrors IDataAdviseHolder::SendOnDataChange: obtains fresh data via
        // IDataObject::GetData before calling IAdviseSink::OnDataChange.
        public void SendOnDataChange(IDataObject owner)
        {
            uint[] cookies;
            lock (m_entries)
            {
                cookies = new uint[m_entries.Count];
                m_entries.Keys.CopyTo(cookies, 0);
            }
            foreach (uint cookie in cookies) SendOne(cookie, owner);
        }

        void SendOne(uint cookie, IDataObject owner)
        {
            Entry entry;
            lock (m_entries)
            {
                if (!m_entries.TryGetValue(cookie, out entry)) return;
                if ((entry.Advf & Native.ADVF_ONLYONCE) != 0) m_entries.Remove(cookie);
            }
            try
            {
                Native.FORMATETC fmt = entry.Fmt;
                Native.STGMEDIUM med = new Native.STGMEDIUM();
                bool deliver = (entry.Advf & Native.ADVF_NODATA) != 0;
                if (!deliver && owner.GetData(ref fmt, out med) == Native.S_OK)
                    deliver = true;
                if (deliver)
                {
                    Program.LogWrite("DataAdviseHolder.OnDataChange cf=" + fmt.cfFormat + " tymed=" + med.tymed);
                    // IAdviseSink::OnDataChange Remarks: "Since the caller owns the medium,
                    // the advise sink should not free it." The caller (we) must release it,
                    // on both success and failure paths; previously the success path leaked
                    // the HENHMETAFILE/HGLOBAL returned by GetData.
                    try
                    {
                        entry.Sink.OnDataChange(ref fmt, ref med);
                        Program.LogWrite("DataAdviseHolder.OnDataChange done cf=" + fmt.cfFormat);
                    }
                    finally { Native.ReleaseStgMedium(ref med); }
                }
            }
            catch (Exception ex) { Program.LogWrite("DataAdviseHolder notify failed: " + ex.Message); }
            if ((entry.Advf & Native.ADVF_ONLYONCE) != 0) Release(entry);
        }

        public void Clear()
        {
            Entry[] snapshot;
            lock (m_entries)
            {
                snapshot = new Entry[m_entries.Count];
                m_entries.Values.CopyTo(snapshot, 0);
                m_entries.Clear();
            }
            foreach (Entry e in snapshot) Release(e);
        }

        static void Release(Entry e)
        {
            if (e != null && e.Sink != null && Marshal.IsComObject(e.Sink))
            {
                try { Marshal.ReleaseComObject(e.Sink); } catch { }
            }
        }
    }
}
