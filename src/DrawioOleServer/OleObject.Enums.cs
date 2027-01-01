using System;
using System.Runtime.InteropServices;

namespace DrawioOleServer
{
    [ComVisible(true), ClassInterface(ClassInterfaceType.None)]
    public sealed class EnumFormatEtcImpl : IEnumFORMATETC
    {
        readonly Native.FORMATETC[] m_items = {
            new Native.FORMATETC { cfFormat = Native.CF_ENHMETAFILE, dwAspect = Native.DVASPECT_CONTENT, lindex = -1, tymed = Native.TYMED_ENHMF },
            new Native.FORMATETC { cfFormat = Native.CF_METAFILEPICT, dwAspect = Native.DVASPECT_CONTENT, lindex = -1, tymed = Native.TYMED_MFPICT },
            new Native.FORMATETC { cfFormat = Native.CF_UNICODETEXT, dwAspect = Native.DVASPECT_CONTENT, lindex = -1, tymed = Native.TYMED_HGLOBAL },
            new Native.FORMATETC { cfFormat = DrawioOleObject.EmbeddedClipboardFormat, dwAspect = Native.DVASPECT_CONTENT, lindex = -1, tymed = Native.TYMED_HGLOBAL },
            new Native.FORMATETC { cfFormat = DrawioOleObject.ObjectDescriptorClipboardFormat, dwAspect = Native.DVASPECT_CONTENT, lindex = -1, tymed = Native.TYMED_HGLOBAL }
        };
        int m_index;
        public EnumFormatEtcImpl() { }
        EnumFormatEtcImpl(int index) { m_index = index; }
        public int Next(uint celt, IntPtr rgelt, IntPtr pceltFetched)
        {
            // IEnumXXXX::Next: pceltFetched may be NULL only when celt == 1; rgelt must
            // always point to a buffer of celt elements.
            if (celt > 0 && rgelt == IntPtr.Zero) return Native.E_POINTER;
            if (celt > 1 && pceltFetched == IntPtr.Zero) return Native.E_INVALIDARG;
            uint fetched = 0;
            int size = Marshal.SizeOf(typeof(Native.FORMATETC));
            while (fetched < celt && m_index < m_items.Length)
            {
                Marshal.StructureToPtr(m_items[m_index++], new IntPtr(rgelt.ToInt64() + fetched * size), false);
                fetched++;
            }
            // IEnumFORMATETC::Next explicitly allows pceltFetched == NULL when celt == 1.
            if (pceltFetched != IntPtr.Zero) Marshal.WriteInt32(pceltFetched, (int)fetched);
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
        public int Next(uint celt, IntPtr rgelt, IntPtr pceltFetched)
        {
            if (celt > 0 && rgelt == IntPtr.Zero) return Native.E_POINTER;
            if (celt > 1 && pceltFetched == IntPtr.Zero) return Native.E_INVALIDARG;
            uint fetched = 0;
            int size = Marshal.SizeOf(typeof(Native.OLEVERB));
            while (fetched < celt && m_index < m_items.Length)
            {
                Marshal.StructureToPtr(m_items[m_index++], new IntPtr(rgelt.ToInt64() + fetched * size), false);
                fetched++;
            }
            // IEnumOLEVERB::Next explicitly allows pceltFetched == NULL when celt == 1.
            if (pceltFetched != IntPtr.Zero) Marshal.WriteInt32(pceltFetched, (int)fetched);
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
