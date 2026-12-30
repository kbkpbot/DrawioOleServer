using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using Microsoft.Web.WebView2.Core;

namespace DrawioOleServer
{
    sealed class EditorWindow
    {
        const string CLASS_NAME = "DrawioOleEditor";
        const string VIRTUAL_HOST = "drawio.ole.local";
        const uint WS_OVERLAPPEDWINDOW = 0x00CF0000;
        const uint WS_CLIPCHILDREN = 0x02000000;
        const uint WS_CLIPSIBLINGS = 0x04000000;
        static readonly Dictionary<DrawioOleObject, EditorWindow> s_windows = new Dictionary<DrawioOleObject, EditorWindow>();
        static System.Drawing.Icon s_icon;
        static CoreWebView2Environment s_env;
        static Program.WndProcDelegate s_wndProc;
        static bool s_classRegistered;

        readonly DrawioOleObject m_owner;
        IntPtr m_hwnd;
        CoreWebView2Controller m_controller;
        EmbedBridge m_bridge;

        public static int ActiveWindowCount { get { lock (s_windows) return s_windows.Count; } }

        internal static void Shutdown()
        {
            lock (s_windows)
            {
                foreach (var w in s_windows.Values) w.DisposeWindow();
                s_windows.Clear();
            }
            // Leave shared environment to OS process cleanup (see PreviewRenderer.Shutdown).
            s_env = null;
        }

        internal static CoreWebView2Environment SharedEnvironment
        {
            get
            {
                if (s_env == null)
                {
                    string userData = Path.Combine(Path.GetTempPath(), "drawio-ole-server-wv2");
                    Directory.CreateDirectory(userData);
                    s_env = Program.WaitPumped(CoreWebView2Environment.CreateAsync(null, userData, null));
                }
                return s_env;
            }
        }

        public static bool IsOpen(DrawioOleObject owner) { lock (s_windows) return s_windows.ContainsKey(owner); }

        internal static EmbedBridge GetBridge(DrawioOleObject owner)
        {
            lock (s_windows)
            {
                EditorWindow w;
                return s_windows.TryGetValue(owner, out w) ? w.m_bridge : null;
            }
        }

        EditorWindow(DrawioOleObject owner) { m_owner = owner; }

        public static void Open(DrawioOleObject owner)
        {
            Program.RunOnSta(() =>
            {
                lock (s_windows)
                {
                    EditorWindow existing;
                    if (s_windows.TryGetValue(owner, out existing))
                    {
                        Native.ShowWindow(existing.m_hwnd, 9);
                        Native.SetForegroundWindow(existing.m_hwnd);
                        return;
                    }
                    EditorWindow w = new EditorWindow(owner);
                    w.Create();
                    s_windows[owner] = w;
                    Program.LogWrite("Editor window opened hwnd=" + w.m_hwnd);
                }
            });
        }

        public static void CloseIfOwner(DrawioOleObject owner)
        {
            Program.RunOnSta(() =>
            {
                EditorWindow w;
                lock (s_windows)
                {
                    if (!s_windows.TryGetValue(owner, out w)) return;
                    s_windows.Remove(owner);
                }
                w.DisposeWindow();
                Program.CheckExitNow();
            });
        }

        public static IntPtr GetHwnd(DrawioOleObject owner)
        {
            lock (s_windows)
            {
                EditorWindow w;
                return s_windows.TryGetValue(owner, out w) ? w.m_hwnd : IntPtr.Zero;
            }
        }

        void Create()
        {
            if (!s_classRegistered)
            {
                if (s_icon == null)
                {
                    try
                    {
                        string iconPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "webapp", "favicon.ico");
                        if (File.Exists(iconPath)) s_icon = new System.Drawing.Icon(iconPath);
                    }
                    catch (Exception ex) { Program.LogWrite("Icon load failed: " + ex.Message); }
                }
                s_wndProc = WndProc;
                Native.WNDCLASS wc = new Native.WNDCLASS();
                wc.lpfnWndProc = Marshal.GetFunctionPointerForDelegate(s_wndProc);
                wc.hInstance = Native.GetModuleHandle(null);
                wc.hbrBackground = Native.GetSysColorBrush(5);
                wc.hIcon = s_icon != null ? s_icon.Handle : IntPtr.Zero;
                wc.lpszClassName = CLASS_NAME;
                Native.RegisterClass(ref wc);
                s_classRegistered = true;
            }
            m_hwnd = Native.CreateWindowEx(0, CLASS_NAME, "Draw.io Diagram - OLE Editor",
                WS_OVERLAPPEDWINDOW | WS_CLIPCHILDREN | WS_CLIPSIBLINGS,
                60, 60, 1100, 720, IntPtr.Zero, IntPtr.Zero, Native.GetModuleHandle(null), IntPtr.Zero);
            if (m_hwnd == IntPtr.Zero) throw new InvalidOperationException("CreateWindowEx failed");
            if (s_icon != null)
            {
                Native.SendMessage(m_hwnd, 0x0080 /*WM_SETICON*/, new IntPtr(1 /*ICON_BIG*/), s_icon.Handle);
                Native.SendMessage(m_hwnd, 0x0080 /*WM_SETICON*/, new IntPtr(0 /*ICON_SMALL*/), s_icon.Handle);
            }
            Native.ShowWindow(m_hwnd, 9);
            InitWebView2(1100, 720);
            Native.SetForegroundWindow(m_hwnd);
        }

        void InitWebView2(int w, int h)
        {
            try
            {
                m_controller = Program.WaitPumped(SharedEnvironment.CreateCoreWebView2ControllerAsync(m_hwnd));
            m_controller.Bounds = new Rectangle(0, 0, w, h);
            m_controller.IsVisible = true;
            CoreWebView2 webview = m_controller.CoreWebView2;
            webview.Settings.AreDefaultScriptDialogsEnabled = false; // prevent JS confirm/beforeunload from blocking close
            webview.WindowCloseRequested += (s, e) => Program.PostSta(() => CloseIfOwner(m_owner));
            string webapp = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "webapp");
            webview.SetVirtualHostNameToFolderMapping(VIRTUAL_HOST, webapp, CoreWebView2HostResourceAccessKind.Allow);
            m_bridge = new EmbedBridge(webview, m_owner, () => CloseIfOwner(m_owner));
            string url = "http://" + VIRTUAL_HOST + "/index.html?embed=1&proto=json&spin=1&ui=atlas&saveAndExit=1";
            Program.LogWrite("Navigating to " + url);
            webview.Navigate(url);
            }
            catch (Exception ex)
            {
                Program.LogWrite("WebView2 initialization failed: " + ex);
                System.Windows.Forms.MessageBox.Show(
                    "无法初始化 WebView2 编辑器组件，请安装 Microsoft Edge WebView2 Evergreen Runtime。\n" + ex.Message,
                    "Draw.io OLE Server", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Error);
                throw;
            }
        }

        void DisposeWindow()
        {
            if (m_hwnd != IntPtr.Zero) Native.PostMessage(m_hwnd, 0x0010 /*WM_CLOSE*/, IntPtr.Zero, IntPtr.Zero);
        }

        IntPtr WndProc(IntPtr hWnd, uint msg, IntPtr wParam, IntPtr lParam)
        {
            if (msg == 0x000F /*WM_PAINT*/)
            {
                Native.PAINTSTRUCT ps;
                Native.BeginPaint(hWnd, out ps);
                Native.EndPaint(hWnd, ref ps);
                return IntPtr.Zero;
            }
            if (msg == 0x0005 /*WM_SIZE*/)
            {
                if (m_controller != null)
                {
                    int w = (int)(lParam.ToInt64() & 0xFFFF), h = (int)((lParam.ToInt64() >> 16) & 0xFFFF);
                    if (w > 0 && h > 0) m_controller.Bounds = new Rectangle(0, 0, w, h);
                }
                return IntPtr.Zero;
            }
            if (msg == 0x0002 /*WM_DESTROY*/)
            {
                // Let DefWindowProc handle WM_CLOSE -> DestroyWindow; do all cleanup here
                // so reentrant SC_CLOSE/WM_CLOSE dispatch can never lose the close request.
                lock (s_windows) s_windows.Remove(m_owner);
                m_hwnd = IntPtr.Zero;
                CoreWebView2Controller controller = m_controller;
                m_controller = null;
                if (controller != null)
                {
                    CoreWebView2Controller captured = controller;
                    Program.PostSta(() => { try { captured.Close(); } catch { } });
                }
                Program.CheckExitNow();
                return IntPtr.Zero;
            }
            return Native.DefWindowProc(hWnd, msg, wParam, lParam);
        }
    }
}
