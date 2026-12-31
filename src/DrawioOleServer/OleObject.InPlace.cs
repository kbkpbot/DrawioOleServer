using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;

namespace DrawioOleServer
{
    partial class DrawioOleObject
    {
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
}
