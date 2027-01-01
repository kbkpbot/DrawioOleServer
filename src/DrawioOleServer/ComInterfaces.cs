using System;
using System.Runtime.InteropServices;

namespace DrawioOleServer
{
    public static class Native
    {
        public const uint COINIT_APARTMENTTHREADED = 0x2;
        public const uint CLSCTX_LOCAL_SERVER = 0x4;
        public const uint REGCLS_MULTIPLEUSE = 0x1;
        public const int S_OK = 0;
        public const int S_FALSE = 1;
        public const int DATA_S_SAMEFORMATETC = 0x00040130;
        public const int E_NOTIMPL = unchecked((int)0x80004001);
        public const int MK_E_UNAVAILABLE = unchecked((int)0x800401E3);
        public const int E_FAIL = unchecked((int)0x80004005);
        public const int E_NOINTERFACE = unchecked((int)0x80004002);
        public const int E_INVALIDARG = unchecked((int)0x80070057);
        public const int DV_E_FORMATETC = unchecked((int)0x80040064);
        // winerror.h: DV_E_DVASPECT = 0x8004006B (0x80040066 is DV_E_STGMEDIUM).
        public const int DV_E_ASPECT = unchecked((int)0x8004006B);
        public const int DV_E_LINDEX = unchecked((int)0x80040068);
        public const int DV_E_TYMED = unchecked((int)0x80040069);
        public const int CLASS_E_NOAGGREGATION = unchecked((int)0x80040110);
        public const int OLE_E_NOCONNECTION = unchecked((int)0x80040004);
        public const int OLE_E_ADVISENOTSUPPORTED = unchecked((int)0x80040003);
        public const int OLEIVERB_PRIMARY = 0;
        public const int OLEIVERB_SHOW = -1;
        public const int OLEIVERB_OPEN = -2;
        public const int OLEIVERB_HIDE = -3;
        public const int OLEIVERB_UIACTIVATE = -4;
        public const int OLEIVERB_INPLACEACTIVATE = -5;
        public const uint OLEMISC_RECOMPOSEONRESIZE = 0x1;
        public const uint OLEMISC_CANTLINKINSIDE = 0x10;
        public const uint OLEMISC_SIMPLEFRAME = 0x20000;
        public const uint OLEMISC_SETCLIENTSITEFIRST = 0x40000;
        public const uint OLEMISC_INSERTABLE = 0x80000;
        public const uint DVASPECT_CONTENT = 1;
        public const uint TYMED_HGLOBAL = 1;
        public const uint TYMED_MFPICT = 32;
        public const uint TYMED_ENHMF = 64;
        public const short CF_METAFILEPICT = 3;
        public const short CF_ENHMETAFILE = 14;
        public const short CF_UNICODETEXT = 13;
        public const uint WM_DESTROY = 0x0002;
        public const uint WM_SIZE = 0x0005;
        public const uint WM_PAINT = 0x000F;
        public const uint WM_CLOSE = 0x0010;
        public const uint WM_SETICON = 0x0080;
        public const int ICON_SMALL = 0;
        public const int ICON_BIG = 1;
        public const int SW_SHOW = 9;
        public const uint GA_ROOT = 2;
        public const int LOGPIXELSX = 88;
        public const int MM_ANISOTROPIC = 8;
        public const uint ADVF_NODATA = 1;
        public const uint ADVF_PRIMEFIRST = 2;
        public const uint ADVF_ONLYONCE = 4;
        public const uint WM_APP = 0x8000;
        public const uint WM_RUN_ON_STA = WM_APP + 1;

        [StructLayout(LayoutKind.Sequential)]
        public struct POINT { public int x, y; }
        [StructLayout(LayoutKind.Sequential)]
        public struct SIZE { public int cx, cy; }
        [StructLayout(LayoutKind.Sequential)]
        public struct RECT { public int left, top, right, bottom; }
        [StructLayout(LayoutKind.Sequential)]
        public struct MSG
        {
            public IntPtr hwnd;
            public uint message;
            public IntPtr wParam;
            public IntPtr lParam;
            public uint time;
            public POINT pt;
        }
        [StructLayout(LayoutKind.Sequential)]
        public struct WNDCLASS
        {
            public uint style;
            public IntPtr lpfnWndProc;
            public int cbClsExtra;
            public int cbWndExtra;
            public IntPtr hInstance;
            public IntPtr hIcon;
            public IntPtr hCursor;
            public IntPtr hbrBackground;
            public string lpszMenuName;
            public string lpszClassName;
        }
        [StructLayout(LayoutKind.Sequential)]
        public struct PAINTSTRUCT
        {
            public IntPtr hdc; public bool fErase; public RECT rcPaint;
            public bool fRestore; public bool fIncUpdate;
            // Native PAINTSTRUCT ends with BYTE rgbReserved[32] (sizeof == 72 on x64).
            // Without SizeConst the CLR marshals a struct array field as a pointer (LPArray),
            // making the managed struct 48 bytes and letting BeginPaint overflow the buffer.
            [MarshalAs(UnmanagedType.ByValArray, SizeConst = 32)] public byte[] rgbReserved;
        }
        [StructLayout(LayoutKind.Sequential)]
        public struct OLEINPLACEFRAMEINFO
        {
            public uint cbSize; public int fMDIApp; public IntPtr hwndFrame;
            public IntPtr haccel; public uint cAccelEntries;
        }
        [StructLayout(LayoutKind.Sequential)]
        public struct FORMATETC
        {
            public short cfFormat; public IntPtr ptd; public uint dwAspect;
            public int lindex; public uint tymed;
        }
        [StructLayout(LayoutKind.Sequential)]
        public struct STGMEDIUM
        {
            public uint tymed; public IntPtr union;
            [MarshalAs(UnmanagedType.IUnknown)] public object pUnkForRelease;
        }
        [StructLayout(LayoutKind.Sequential)]
        public struct OLEVERB
        {
            public int iVerb;
            [MarshalAs(UnmanagedType.LPWStr)] public string lpszVerbName;
            public uint fuFlags;
            public uint grfAttribs;
        }
        [StructLayout(LayoutKind.Sequential)]
        public struct BITMAPINFOHEADER
        {
            public uint biSize; public int biWidth, biHeight; public ushort biPlanes, biBitCount;
            public uint biCompression, biSizeImage; public int biXPelsPerMeter, biYPelsPerMeter;
            public uint biClrUsed, biClrImportant;
        }
        [StructLayout(LayoutKind.Sequential)]
        public struct BITMAPINFO { public BITMAPINFOHEADER bmiHeader; public uint bmiColors; }
        [StructLayout(LayoutKind.Sequential)]
        public struct METAFILEPICT { public int mm; public int xExt; public int yExt; public IntPtr hMF; }

        [DllImport("ole32.dll", PreserveSig = false)] public static extern void CoCreateInstance(ref Guid rclsid, IntPtr pUnkOuter, uint dwClsContext, ref Guid riid, [MarshalAs(UnmanagedType.IUnknown)] out object ppv);
        [DllImport("ole32.dll", PreserveSig = false)] public static extern void CoGetClassObject(ref Guid rclsid, uint dwClsContext, IntPtr pServerInfo, ref Guid riid, [MarshalAs(UnmanagedType.IUnknown)] out object ppv);
        [DllImport("ole32.dll")] public static extern int CoInitializeEx(IntPtr pvReserved, uint dwCoInit);
        [DllImport("ole32.dll")] public static extern int OleInitialize(IntPtr pvReserved);
        [DllImport("ole32.dll")] public static extern void OleUninitialize();
        [DllImport("ole32.dll")] public static extern void CoUninitialize();
        [DllImport("ole32.dll")] public static extern int CoRegisterClassObject(ref Guid rclsid, [MarshalAs(UnmanagedType.IUnknown)] object pUnk, uint dwClsContext, uint flags, out uint lpdwRegister);
        [DllImport("ole32.dll")] public static extern int CoRevokeClassObject(uint dwRegister);
        [DllImport("ole32.dll", PreserveSig = false)] public static extern void StgCreateDocfile([MarshalAs(UnmanagedType.LPWStr)] string pwcsName, uint grfMode, uint reserved, [MarshalAs(UnmanagedType.Interface)] out IStorage ppstgOpen);
        [DllImport("ole32.dll", PreserveSig = false)] public static extern void WriteClassStg(IStorage pstg, ref Guid rclsid);
        [DllImport("ole32.dll", PreserveSig = false)] public static extern void ReadClassStg(IStorage pstg, out Guid pclsid);
        [DllImport("ole32.dll", PreserveSig = false)] public static extern void OleCreate(ref Guid rclsid, ref Guid riid, uint renderOpt, IntPtr pFormatEtc, IntPtr pClientSite, IStorage pStg, [MarshalAs(UnmanagedType.IUnknown)] out object ppvObj);
        [DllImport("ole32.dll", PreserveSig = false)] public static extern void OleSave([MarshalAs(UnmanagedType.Interface)] IPersistStorage pPersist, IStorage pStg, int fSameAsLoad);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern uint RegisterClipboardFormat(string lpszFormat);
        [DllImport("ole32.dll", PreserveSig = false)] public static extern void OleSetClipboard([MarshalAs(UnmanagedType.Interface)] IDataObject pDataObj);
        [DllImport("ole32.dll", PreserveSig = false)] public static extern void OleGetClipboard([MarshalAs(UnmanagedType.Interface)] out IDataObject ppDataObj);

        [DllImport("user32.dll")] public static extern int GetMessage(out MSG lpMsg, IntPtr hWnd, uint wMsgFilterMin, uint wMsgFilterMax);
        [DllImport("user32.dll")] public static extern bool PeekMessage(out MSG lpMsg, IntPtr hWnd, uint wMsgFilterMin, uint wMsgFilterMax, uint wRemoveMsg);
        [DllImport("user32.dll")] public static extern bool DispatchMessage(ref MSG lpMsg);
        [DllImport("user32.dll")] public static extern bool TranslateMessage(ref MSG lpMsg);
        [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);
        [DllImport("user32.dll")] public static extern void PostQuitMessage(int nExitCode);
        [DllImport("user32.dll", CharSet = CharSet.Auto)] public static extern IntPtr CreateWindowEx(uint dwExStyle, string lpClassName, string lpWindowName, uint dwStyle, int x, int y, int nWidth, int nHeight, IntPtr hWndParent, IntPtr hMenu, IntPtr hInstance, IntPtr lpParam);
        [DllImport("user32.dll")] public static extern bool DestroyWindow(IntPtr hWnd);
        [DllImport("user32.dll")] public static extern ushort RegisterClass(ref WNDCLASS lpWndClass);
        [DllImport("kernel32.dll", CharSet = CharSet.Auto)] public static extern IntPtr GetModuleHandle(string lpModuleName);
        [DllImport("user32.dll")] internal static extern IntPtr DefWindowProc(IntPtr hWnd, uint msg, IntPtr wParam, IntPtr lParam);
        [DllImport("user32.dll")] public static extern IntPtr BeginPaint(IntPtr hWnd, out PAINTSTRUCT lpPaint);
        [DllImport("user32.dll")] public static extern bool EndPaint(IntPtr hWnd, ref PAINTSTRUCT lpPaint);
        [DllImport("user32.dll")] public static extern IntPtr GetSysColorBrush(int nIndex);
        [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter, int x, int y, int cx, int cy, uint uFlags);
        [DllImport("user32.dll")] public static extern bool IsWindow(IntPtr hWnd);
        [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr hWnd);
        [DllImport("user32.dll")] public static extern bool GetClientRect(IntPtr hWnd, out RECT lpRect);
        [DllImport("user32.dll")] public static extern IntPtr GetAncestor(IntPtr hWnd, uint gaFlags);
        [DllImport("user32.dll")] public static extern IntPtr SendMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);
        [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
        [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
        [DllImport("user32.dll")] public static extern bool SetFocus(IntPtr hWnd);
        [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int MessageBox(IntPtr hWnd, string text, string caption, uint type);
        public const uint MB_YESNOCANCEL = 0x00000003;
        public const uint MB_ICONQUESTION = 0x00000020;
        public const int IDYES = 6;
        public const int IDNO = 7;
        [DllImport("gdi32.dll")] public static extern int GetDeviceCaps(IntPtr hDC, int nIndex);
        [DllImport("user32.dll")] public static extern IntPtr GetDC(IntPtr hWnd);
        [DllImport("user32.dll")] public static extern int ReleaseDC(IntPtr hWnd, IntPtr hDC);
        [DllImport("user32.dll")] public static extern int DrawText(IntPtr hDC, string lpString, int nCount, ref RECT lpRect, uint uFormat);
        [DllImport("gdi32.dll")] public static extern bool FillRect(IntPtr hDC, ref RECT lprc, IntPtr hbr);
        [DllImport("gdi32.dll")] public static extern IntPtr CreateEnhMetaFile(IntPtr hdcRef, string lpFilename, ref RECT lpRect, string lpDescription);
        [DllImport("gdi32.dll")] public static extern IntPtr CloseEnhMetaFile(IntPtr hdc);
        [DllImport("gdi32.dll")] public static extern bool PlayEnhMetaFile(IntPtr hdc, IntPtr hemf, ref RECT lpRect);
        [DllImport("gdi32.dll")] public static extern IntPtr SetEnhMetaFileBits(uint cbBuffer, byte[] lpBuffer);
        [DllImport("gdi32.dll")] public static extern bool DeleteEnhMetaFile(IntPtr hemf);
        [DllImport("gdi32.dll")] public static extern uint GetEnhMetaFileBits(IntPtr hemf, uint cbBuffer, byte[] lpbBuffer);
        [DllImport("gdi32.dll")] public static extern IntPtr CreateMetaFile(string lpString);
        [DllImport("gdi32.dll")] public static extern IntPtr CloseMetaFile(IntPtr hdc);
        [DllImport("gdi32.dll")] public static extern int SetMapMode(IntPtr hdc, int fnMapMode);
        [DllImport("gdi32.dll")] public static extern bool SetWindowExtEx(IntPtr hdc, int x, int y, IntPtr lpSize);
        [DllImport("gdi32.dll")] public static extern bool SetViewportExtEx(IntPtr hdc, int x, int y, IntPtr lpSize);
        [DllImport("gdi32.dll")] public static extern int StretchDIBits(IntPtr hdc, int xDest, int yDest, int wDest, int hDest, int xSrc, int ySrc, int wSrc, int hSrc, IntPtr lpBits, ref BITMAPINFO lpbmi, uint fuColorUse, uint dwRop);
        [DllImport("gdi32.dll")] public static extern IntPtr CreateDIBSection(IntPtr hdc, ref BITMAPINFO pbmi, uint usage, out IntPtr ppvBits, IntPtr hSection, uint offset);
        [DllImport("gdi32.dll")] public static extern IntPtr CreateCompatibleDC(IntPtr hdc);
        [DllImport("gdi32.dll")] public static extern IntPtr SelectObject(IntPtr hdc, IntPtr hgdiobj);
        [DllImport("gdi32.dll")] public static extern bool DeleteObject(IntPtr hgdiobj);
        [DllImport("gdi32.dll")] public static extern bool DeleteDC(IntPtr hdc);
        [DllImport("kernel32.dll")] public static extern IntPtr GlobalAlloc(uint uFlags, UIntPtr dwBytes);
        [DllImport("kernel32.dll")] public static extern IntPtr GlobalLock(IntPtr hMem);
        [DllImport("kernel32.dll")] public static extern bool GlobalUnlock(IntPtr hMem);
        [DllImport("kernel32.dll")] public static extern IntPtr GlobalFree(IntPtr hMem);
        [DllImport("kernel32.dll")] public static extern void ExitProcess(uint uExitCode);
        [DllImport("ole32.dll")] public static extern void ReleaseStgMedium(ref STGMEDIUM pmedium);
    }

    [ComImport, Guid("00000001-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IClassFactory
    {
        [PreserveSig] int CreateInstance([MarshalAs(UnmanagedType.IUnknown)] object pUnkOuter, ref Guid riid, out IntPtr ppvObject);
        [PreserveSig] int LockServer(int fLock);
    }

    [ComImport, Guid("00000112-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IOleObject
    {
        [PreserveSig] int SetClientSite([MarshalAs(UnmanagedType.Interface)] IOleClientSite pClientSite);
        [PreserveSig] int GetClientSite(out IOleClientSite ppClientSite);
        [PreserveSig] int SetHostNames([MarshalAs(UnmanagedType.LPWStr)] string szContainerApp, [MarshalAs(UnmanagedType.LPWStr)] string szContainerObj);
        [PreserveSig] int Close(uint dwSaveOption);
        [PreserveSig] int SetMoniker(uint dwWhichMoniker, IntPtr pmk);
        [PreserveSig] int GetMoniker(uint dwAssign, uint dwWhichMoniker, out IntPtr ppmk);
        [PreserveSig] int InitFromData(IntPtr pDataObject, int fCreation, uint dwReserved);
        [PreserveSig] int GetClipboardData(uint dwReserved, out IntPtr ppDataObject);
        [PreserveSig] int DoVerb(int iVerb, IntPtr lpmsg, [MarshalAs(UnmanagedType.Interface)] IOleClientSite pActiveSite, int lindex, IntPtr hwndParent, IntPtr lprcPosRect);
        [PreserveSig] int EnumVerbs(out IEnumOLEVERB ppEnumOleVerb);
        [PreserveSig] int Update();
        [PreserveSig] int IsUpToDate();
        [PreserveSig] int GetUserClassID(out Guid pClsid);
        [PreserveSig] int GetUserType(uint dwFormOfType, out IntPtr pszUserType);
        [PreserveSig] int SetExtent(uint dwDrawAspect, ref Native.SIZE psizel);
        [PreserveSig] int GetExtent(uint dwDrawAspect, out Native.SIZE psizel);
        [PreserveSig] int Advise([MarshalAs(UnmanagedType.Interface)] IAdviseSink pAdvSink, out uint pdwConnection);
        [PreserveSig] int Unadvise(uint dwConnection);
        [PreserveSig] int EnumAdvise(out IntPtr ppenumAdvise);
        [PreserveSig] int GetMiscStatus(uint dwAspect, out uint pdwStatus);
        [PreserveSig] int SetColorScheme(IntPtr pLogpal);
    }

    [ComImport, Guid("0000010A-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IPersistStorage
    {
        [PreserveSig] int GetClassID(out Guid pClassID);
        [PreserveSig] int IsDirty();
        [PreserveSig] int InitNew([MarshalAs(UnmanagedType.Interface)] IStorage pStg);
        [PreserveSig] int Load([MarshalAs(UnmanagedType.Interface)] IStorage pStg);
        [PreserveSig] int Save([MarshalAs(UnmanagedType.Interface)] IStorage pStgSave, int fSameAsLoad);
        [PreserveSig] int SaveCompleted([MarshalAs(UnmanagedType.Interface)] IStorage pStgNew);
        [PreserveSig] int HandsOffStorage();
    }

    [ComImport, Guid("0000010B-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IPersistFile
    {
        [PreserveSig] int GetClassID(out Guid pClassID);
        [PreserveSig] int IsDirty();
        [PreserveSig] int Load([MarshalAs(UnmanagedType.LPWStr)] string pszFileName, uint dwMode);
        [PreserveSig] int Save([MarshalAs(UnmanagedType.LPWStr)] string pszFileName, int fRemember);
        [PreserveSig] int SaveCompleted([MarshalAs(UnmanagedType.LPWStr)] string pszFileName);
        [PreserveSig] int GetCurFile(out IntPtr ppszFileName);
    }

    [ComImport, Guid("00000127-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IViewObject2
    {
        [PreserveSig] int Draw(uint dwDrawAspect, int lindex, IntPtr pvAspect, IntPtr ptd, IntPtr hdcTargetDev, IntPtr hdcDraw, IntPtr lprcBounds, IntPtr lprcWBounds, IntPtr pfnContinue, uint dwContinue);
        [PreserveSig] int GetColorSet(uint dwDrawAspect, int lindex, IntPtr pvAspect, IntPtr ptd, IntPtr hdcTargetDev, out IntPtr pColorSet);
        [PreserveSig] int Freeze(uint dwDrawAspect, int lindex, IntPtr pvAspect, out uint pdwFreeze);
        [PreserveSig] int Unfreeze(uint dwFreeze);
        [PreserveSig] int SetAdvise(uint aspects, uint advf, IntPtr pAdvSink);
        // All three out pointers are optional per oleidl.h (caller may pass NULL).
        [PreserveSig] int GetAdvise(IntPtr pAspects, IntPtr pAdvf, IntPtr ppAdvSink);
        [PreserveSig] int GetExtent(uint dwDrawAspect, int lindex, IntPtr ptd, out Native.SIZE psizel);
    }

    [ComImport, Guid("0000010E-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IDataObject
    {
        [PreserveSig] int GetData(ref Native.FORMATETC pformatetcIn, out Native.STGMEDIUM pmedium);
        [PreserveSig] int GetDataHere(ref Native.FORMATETC pformatetc, ref Native.STGMEDIUM pmedium);
        [PreserveSig] int QueryGetData(ref Native.FORMATETC pformatetc);
        [PreserveSig] int GetCanonicalFormatEtc(ref Native.FORMATETC pformatectIn, out Native.FORMATETC pformatetcOut);
        [PreserveSig] int SetData(ref Native.FORMATETC pformatetc, ref Native.STGMEDIUM pmedium, int fRelease);
        [PreserveSig] int EnumFormatEtc(uint dwDirection, out IEnumFORMATETC ppenumFormatEtc);
        [PreserveSig] int DAdvise(ref Native.FORMATETC pformatetc, uint advf, IntPtr pAdvSink, out uint pdwConnection);
        [PreserveSig] int DUnadvise(uint dwConnection);
        [PreserveSig] int EnumDAdvise(out IntPtr ppenumAdvise);
    }

    [ComImport, Guid("00000114-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IOleWindow
    {
        [PreserveSig] int GetWindow(out IntPtr phwnd);
        [PreserveSig] int ContextSensitiveHelp(int fEnterMode);
    }

    [ComImport, Guid("00000113-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IOleInPlaceObject
    {
        [PreserveSig] int GetWindow(out IntPtr phwnd);
        [PreserveSig] int ContextSensitiveHelp(int fEnterMode);
        [PreserveSig] int InPlaceDeactivate();
        [PreserveSig] int UIDeactivate();
        [PreserveSig] int SetObjectRects(IntPtr lprcPosRect, IntPtr lprcClipRect);
        [PreserveSig] int ReactivateAndUndo();
    }

    [ComImport, Guid("00000117-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IOleInPlaceActiveObject
    {
        [PreserveSig] int GetWindow(out IntPtr phwnd);
        [PreserveSig] int ContextSensitiveHelp(int fEnterMode);
        [PreserveSig] int TranslateAccelerator(ref Native.MSG lpmsg);
        [PreserveSig] int OnFrameWindowActivate(int fActivate);
        [PreserveSig] int OnDocWindowActivate(int fActivate);
        [PreserveSig] int ResizeBorder(IntPtr prcBorder, IntPtr pUIWindow, int fFrameWindow);
        [PreserveSig] int EnableModeless(int fEnable);
    }

    [ComImport, Guid("00000119-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IOleInPlaceSite
    {
        [PreserveSig] int GetWindow(out IntPtr phwnd);
        [PreserveSig] int ContextSensitiveHelp(int fEnterMode);
        [PreserveSig] int CanInPlaceActivate();
        [PreserveSig] int OnInPlaceActivate();
        [PreserveSig] int OnUIActivate();
        [PreserveSig] int GetWindowContext(out IntPtr ppFrame, out IntPtr ppDoc, out Native.RECT lprcPosRect, out Native.RECT lprcClipRect, out Native.OLEINPLACEFRAMEINFO lpFrameInfo);
        [PreserveSig] int Scroll(int dx, int dy);
        [PreserveSig] int OnUIDeactivate(int fUndoable);
        [PreserveSig] int OnInPlaceDeactivate();
        [PreserveSig] int DiscardUndoState();
        [PreserveSig] int DeactivateAndUndo();
        [PreserveSig] int OnPosRectChange(IntPtr lprcPosRect);
    }

    [ComImport, Guid("00000118-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IOleClientSite
    {
        [PreserveSig] int SaveObject();
        [PreserveSig] int GetMoniker(uint dwAssign, uint dwWhichMoniker, out IntPtr ppmk);
        [PreserveSig] int GetContainer(out IntPtr ppContainer);
        [PreserveSig] int ShowObject();
        [PreserveSig] int OnShowWindow(int fShow);
        [PreserveSig] int RequestNewObjectLayout();
    }

    [ComImport, Guid("0000010F-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IAdviseSink
    {
        [PreserveSig] int OnDataChange(ref Native.FORMATETC pFormatetc, ref Native.STGMEDIUM pStgMedium);
        [PreserveSig] int OnViewChange(uint dwAspect, int lindex);
        [PreserveSig] int OnRename(IntPtr pmk);
        [PreserveSig] int OnSave();
        [PreserveSig] int OnClose();
    }

    [ComImport, Guid("00000103-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IEnumFORMATETC
    {
        [PreserveSig] int Next(uint celt, IntPtr rgelt, IntPtr pceltFetched);
        [PreserveSig] int Skip(uint celt);
        [PreserveSig] int Reset();
        [PreserveSig] int Clone(out IEnumFORMATETC ppenum);
    }

    [ComImport, Guid("00000104-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IEnumOLEVERB
    {
        [PreserveSig] int Next(uint celt, IntPtr rgelt, IntPtr pceltFetched);
        [PreserveSig] int Skip(uint celt);
        [PreserveSig] int Reset();
        [PreserveSig] int Clone(out IEnumOLEVERB ppenum);
    }

    [ComImport, Guid("0000000B-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IStorage
    {
        [PreserveSig] int CreateStream([MarshalAs(UnmanagedType.LPWStr)] string pwcsName, uint grfMode, uint reserved1, uint reserved2, out IntPtr ppstm);
        [PreserveSig] int OpenStream([MarshalAs(UnmanagedType.LPWStr)] string pwcsName, IntPtr reserved1, uint grfMode, uint reserved2, out IntPtr ppstm);
        [PreserveSig] int CreateStorage([MarshalAs(UnmanagedType.LPWStr)] string pwcsName, uint grfMode, uint reserved1, uint reserved2, out IntPtr ppstg);
        [PreserveSig] int OpenStorage([MarshalAs(UnmanagedType.LPWStr)] string pwcsName, IntPtr pstgPriority, uint grfMode, IntPtr snbExclude, uint reserved, out IntPtr ppstg);
        [PreserveSig] int CopyTo(uint ciidExclude, IntPtr rgiidExclude, IntPtr snbExclude, IStorage pstgDest);
        [PreserveSig] int MoveElementTo([MarshalAs(UnmanagedType.LPWStr)] string pwcsName, IStorage pstgDest, [MarshalAs(UnmanagedType.LPWStr)] string pwcsNewName, uint grfFlags);
        [PreserveSig] int Commit(uint grfCommitFlags);
        [PreserveSig] int Revert();
        [PreserveSig] int EnumElements(uint reserved1, IntPtr reserved2, uint reserved3, out IntPtr ppenum);
        [PreserveSig] int DestroyElement([MarshalAs(UnmanagedType.LPWStr)] string pwcsName);
        [PreserveSig] int RenameElement([MarshalAs(UnmanagedType.LPWStr)] string pwcsOldName, [MarshalAs(UnmanagedType.LPWStr)] string pwcsNewName);
        [PreserveSig] int SetElementTimes([MarshalAs(UnmanagedType.LPWStr)] string pwcsName, IntPtr pctime, IntPtr patime, IntPtr pmtime);
        [PreserveSig] int SetClass(ref Guid clsid);
        [PreserveSig] int SetStateBits(uint grfStateBits, uint grfMask);
        [PreserveSig] int Stat(out IntPtr pstatstg, uint grfStatFlag);
    }

    [ComImport, Guid("0000000C-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IStream
    {
        [PreserveSig] int Read(IntPtr pv, uint cb, out uint pcbRead);
        [PreserveSig] int Write(IntPtr pv, uint cb, out uint pcbWritten);
        [PreserveSig] int Seek(long dlibMove, uint dwOrigin, out IntPtr plibNewPosition);
        [PreserveSig] int SetSize(long libNewSize);
        [PreserveSig] int CopyTo(IStream pstm, long cb, out uint pcbRead, out uint pcbWritten);
        [PreserveSig] int Commit(uint grfCommitFlags);
        [PreserveSig] int Revert();
        [PreserveSig] int LockRegion(long libOffset, long cb, uint dwLockType);
        [PreserveSig] int UnlockRegion(long libOffset, long cb, uint dwLockType);
        [PreserveSig] int Stat(out IntPtr pstatstg, uint grfStatFlag);
        [PreserveSig] int Clone(out IStream ppstm);
    }
}
