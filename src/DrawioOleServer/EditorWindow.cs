using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using Microsoft.Web.WebView2.Core;

namespace DrawioOleServer
{
    // Hard offline boundary for every WebView2 instance in this process.
    // PreConfig.js alone does not stop CSP-allowed font/CDN/external-image requests.
    static class OfflineWebView
    {
        public const string VirtualHost = "drawio.ole.local";

        public static void Configure(CoreWebView2 webview, string webappDir)
        {
            webview.Settings.AreDefaultScriptDialogsEnabled = false;
            webview.SetVirtualHostNameToFolderMapping(VirtualHost, webappDir, CoreWebView2HostResourceAccessKind.Allow);
            webview.AddWebResourceRequestedFilter("*", CoreWebView2WebResourceContext.All);
            webview.WebResourceRequested += OnResourceRequested;
        }

        public static void Detach(CoreWebView2 webview)
        {
            if (webview == null) return;
            try { webview.WebResourceRequested -= OnResourceRequested; } catch { }
        }

        public static bool IsAllowed(string uri)
        {
            if (string.IsNullOrEmpty(uri)) return false;
            return uri.StartsWith("http://" + VirtualHost + "/", StringComparison.OrdinalIgnoreCase)
                || uri.StartsWith("https://" + VirtualHost + "/", StringComparison.OrdinalIgnoreCase)
                || uri.StartsWith("data:", StringComparison.OrdinalIgnoreCase)
                || uri.StartsWith("blob:", StringComparison.OrdinalIgnoreCase)
                || uri.StartsWith("about:", StringComparison.OrdinalIgnoreCase)
                || uri.StartsWith("edge://", StringComparison.OrdinalIgnoreCase);
        }

        static void OnResourceRequested(object sender, CoreWebView2WebResourceRequestedEventArgs e)
        {
            string uri = e.Request != null ? e.Request.Uri : "";
            if (IsAllowed(uri)) return;
            Program.LogWrite("BLOCKED external request: " + uri + " [" + e.ResourceContext + "]");
            try
            {
                e.Response = EditorWindow.SharedEnvironment.CreateWebResourceResponse(
                    new MemoryStream(), 403, "Forbidden", "Content-Type: text/plain\r\n");
            }
            catch (Exception ex) { Program.LogWrite("Block response failed: " + ex.Message); }
        }
    }

    sealed class EditorWindow
    {
        const string CLASS_NAME = "DrawioOleEditor";
        const uint WS_POPUP = 0x80000000;
        const uint WS_CAPTION = 0x00C00000;
        const uint WS_SYSMENU = 0x00080000;
        const uint WS_THICKFRAME = 0x00040000;
        const uint WS_MINIMIZEBOX = 0x00020000;
        const uint WS_MAXIMIZEBOX = 0x00010000;
        const uint WS_CLIPCHILDREN = 0x02000000;
        const uint WS_CLIPSIBLINGS = 0x04000000;

        static readonly Dictionary<DrawioOleObject, EditorWindow> s_windows = new Dictionary<DrawioOleObject, EditorWindow>();
        static readonly Dictionary<IntPtr, EditorWindow> s_byHwnd = new Dictionary<IntPtr, EditorWindow>();
        static readonly List<CoreWebView2Controller> s_pendingClose = new List<CoreWebView2Controller>();
        static Program.WndProcDelegate s_wndProc;
        static bool s_classRegistered;
        static System.Drawing.Icon s_icon;
        static readonly object s_envLock = new object();
        static CoreWebView2Environment s_env;
        static System.Threading.Tasks.Task<CoreWebView2Environment> s_envTask;

        readonly DrawioOleObject m_owner;
        readonly IntPtr m_ownerHwnd;
        IntPtr m_hwnd;
        CoreWebView2Controller m_controller;
        EmbedBridge m_bridge;
        EventHandler<object> m_closeHandler;

        public static int ActiveWindowCount { get { lock (s_windows) return s_windows.Count; } }

        public static bool IsOpen(DrawioOleObject owner) { lock (s_windows) return s_windows.ContainsKey(owner); }

        internal static EmbedBridge GetBridge(DrawioOleObject owner)
        {
            lock (s_windows)
            {
                EditorWindow w;
                return s_windows.TryGetValue(owner, out w) ? w.m_bridge : null;
            }
        }

        internal static void Shutdown()
        {
            // Process is exiting: do not Close() Chromium controllers (fast-fail during CLR teardown).
            // Detach handlers so no further callbacks fire into disposed objects.
            lock (s_byHwnd)
            {
                foreach (EditorWindow w in s_byHwnd.Values) w.DetachResources();
                s_byHwnd.Clear();
            }
            lock (s_windows)
            {
                foreach (EditorWindow w in s_windows.Values) w.DetachResources();
                s_windows.Clear();
            }
            lock (s_pendingClose)
            {
                foreach (CoreWebView2Controller c in s_pendingClose)
                {
                    try { OfflineWebView.Detach(c.CoreWebView2); } catch { }
                }
                s_pendingClose.Clear();
            }
            s_env = null;
        }

        // WM_DESTROY must not close the WebView2 controller synchronously (reentrancy),
        // but a subsequent editor reopen must not create a new controller before the
        // previous one is gone (otherwise WebView2 returns 0x80070578).
        static void QueueControllerClose(CoreWebView2Controller controller)
        {
            if (controller == null) return;
            try { OfflineWebView.Detach(controller.CoreWebView2); } catch { }
            lock (s_pendingClose) s_pendingClose.Add(controller);
            Program.PostSta(DrainPendingControllers);
        }

        static void DrainPendingControllers()
        {
            CoreWebView2Controller[] list;
            lock (s_pendingClose)
            {
                if (s_pendingClose.Count == 0) return;
                list = s_pendingClose.ToArray();
                s_pendingClose.Clear();
            }
            foreach (CoreWebView2Controller c in list)
            {
                try { c.Close(); }
                catch (Exception ex) { Program.LogWrite("Controller.Close failed: " + ex.Message); }
            }
        }

        internal static CoreWebView2Environment SharedEnvironment
        {
            get
            {
                // Never pump Win32 messages while holding s_envLock: a pumped message could
                // re-enter this getter on the STA thread. Create the task under the lock and
                // pump only after releasing it.
                System.Threading.Tasks.Task<CoreWebView2Environment> task;
                lock (s_envLock)
                {
                    if (s_env != null) return s_env;
                    if (s_envTask == null)
                    {
                        string userData = Path.Combine(Path.GetTempPath(),
                            "drawio-ole-server-wv2-" + System.Diagnostics.Process.GetCurrentProcess().Id);
                        Directory.CreateDirectory(userData);
                        var options = new CoreWebView2EnvironmentOptions();
                        options.Language = EditorLanguage.SystemCultureName;
                        // Chromium's GPU-process sandbox needs a LowBox/sandboxed launch that
                        // some Windows 10 / driver combinations reject with STATUS_ACCESS_DENIED
                        // (0xC0000022). The browser then logs "GPU process exited unexpectedly"
                        // nine times and fast-fails: the editor page and the hidden preview
                        // WebView stay blank while every load waits for its timeout. Keeping
                        // the renderer/utility sandboxes intact and only relaxing the GPU
                        // process sandbox makes WebView2 work on those machines as well.
                        string args = "--disable-gpu-sandbox";
                        string extraArgs = Environment.GetEnvironmentVariable("DRAWIO_OLE_BROWSER_ARGS");
                        if (!string.IsNullOrEmpty(extraArgs))
                            args = extraArgs;
                        string netlog = Environment.GetEnvironmentVariable("DRAWIO_OLE_DIAG") == "1"
                            ? Environment.GetEnvironmentVariable("DRAWIO_OLE_NETLOG") : null;
                        if (!string.IsNullOrEmpty(netlog))
                            args += " --log-net-log=\"" + netlog + "\" --net-log-capture-mode=Default";
                        options.AdditionalBrowserArguments = args;
                        s_envTask = CoreWebView2Environment.CreateAsync(null, userData, options);
                    }
                    task = s_envTask;
                }
                CoreWebView2Environment env;
                try { env = Program.WaitPumped(task); }
                catch
                {
                    // A faulted CreateAsync task must not be cached forever: allow a later
                    // activation to retry WebView2 initialization.
                    lock (s_envLock) s_envTask = null;
                    throw;
                }
                lock (s_envLock) { s_env = env; s_envTask = null; return env; }
            }
        }

        bool m_closePromptPending;
        bool m_forceClose;
        bool m_ownerClosedNotified;
        System.Threading.Timer m_closeQueryTimer;

        EditorWindow(DrawioOleObject owner, IntPtr ownerHwnd) { m_owner = owner; m_ownerHwnd = ownerHwnd; }

        void ForceCloseWindow(IntPtr hWnd)
        {
            m_forceClose = true;
            Native.PostMessage(hWnd, Native.WM_CLOSE, IntPtr.Zero, IntPtr.Zero);
        }

        void NotifyOwnerClosed()
        {
            if (m_ownerClosedNotified) return;
            m_ownerClosedNotified = true;
            lock (s_windows)
            {
                EditorWindow cur;
                if (s_windows.TryGetValue(m_owner, out cur) && cur == this) s_windows.Remove(m_owner);
            }
            try { m_owner.ForceRefreshPreview(); }
            catch (Exception ex) { Program.LogWrite("ForceRefreshPreview failed: " + ex.Message); }
            try { m_owner.OnEditorClosed(); }
            catch (Exception ex) { Program.LogWrite("OnEditorClosed failed: " + ex.Message); }
        }

        void DetachResources()
        {
            if (m_closeQueryTimer != null) { m_closeQueryTimer.Dispose(); m_closeQueryTimer = null; }
            if (m_controller != null)
            {
                try { OfflineWebView.Detach(m_controller.CoreWebView2); } catch { }
            }
            if (m_bridge != null) { m_bridge.Dispose(); m_bridge = null; }
            if (m_closeHandler != null)
            {
                if (m_controller != null)
                {
                    try { m_controller.CoreWebView2.WindowCloseRequested -= m_closeHandler; } catch { }
                }
                m_closeHandler = null;
            }
        }

        public static bool Open(DrawioOleObject owner, IntPtr ownerHwnd)
        {
            bool opened = false;
            Program.RunOnSta(() =>
            {
                // Hold a server lock across WebView2 creation: a slow init must not be
                // mistaken for an idle server by the 5s exit-check timer.
                Program.AddLock(true);
                try
                {
                    EditorWindow existing;
                    lock (s_windows) s_windows.TryGetValue(owner, out existing);
                    if (existing != null && Native.IsWindow(existing.m_hwnd))
                    {
                        Native.ShowWindow(existing.m_hwnd, Native.SW_SHOW);
                        BringToFront(existing.m_hwnd);
                        opened = true;
                        return;
                    }
                    Program.LogWrite("EditorWindow.Open creating new window, owner=" + owner.GetHashCode());
                    EditorWindow w = new EditorWindow(owner, ownerHwnd);
                    try
                    {
                        w.Create();
                    }
                    catch (Exception ex)
                    {
                        Program.LogWrite("EditorWindow.Create failed: " + ex);
                        w.DetachResources();
                        CoreWebView2Controller controller = w.m_controller;
                        w.m_controller = null;
                        if (w.m_hwnd != IntPtr.Zero)
                        {
                            lock (s_byHwnd) s_byHwnd.Remove(w.m_hwnd);
                            Native.DestroyWindow(w.m_hwnd);
                            w.m_hwnd = IntPtr.Zero;
                        }
                        QueueControllerClose(controller);
                        return;
                    }
                    lock (s_windows)
                    {
                        s_windows.Remove(owner);
                        s_windows[owner] = w;
                    }
                    Program.LogWrite("Editor window opened hwnd=" + w.m_hwnd);
                    opened = true;
                }
                finally { Program.AddLock(false); }
            });
            return opened;
        }

        public static void CloseIfOwner(DrawioOleObject owner)
        {
            Program.RunOnSta(() =>
            {
                EditorWindow w;
                lock (s_windows) s_windows.TryGetValue(owner, out w);
                if (w != null && w.m_hwnd != IntPtr.Zero)
                {
                    // Synchronous WM_CLOSE on the STA thread: the window is gone before
                    // returning, so an immediate reopen cannot hit the closing-window race.
                    Native.SendMessage(w.m_hwnd, Native.WM_CLOSE, IntPtr.Zero, IntPtr.Zero);
                }
                else
                {
                    lock (s_windows) s_windows.Remove(owner);
                    Program.CheckExitNow();
                }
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
            if (!s_classRegistered) RegisterClass();
            IntPtr owner = (m_ownerHwnd != IntPtr.Zero && Native.IsWindow(m_ownerHwnd) &&
                Native.IsWindowVisible(m_ownerHwnd) &&
                Native.GetAncestor(m_ownerHwnd, Native.GA_ROOT) == m_ownerHwnd)
                ? m_ownerHwnd : IntPtr.Zero;
            uint style = WS_POPUP | WS_CAPTION | WS_SYSMENU | WS_THICKFRAME |
                         WS_MINIMIZEBOX | WS_MAXIMIZEBOX | WS_CLIPCHILDREN | WS_CLIPSIBLINGS;
            // Process is DPI-aware, so WorkingArea is in physical pixels. Size the editor to a
            // comfortable fraction of the display rather than a fixed 1100x720 (which becomes
            // tiny at 200% scaling).
            System.Drawing.Rectangle work = System.Windows.Forms.SystemInformation.WorkingArea;
            int w = Math.Max(900, Math.Min((int)(work.Width * 0.72), work.Width - 80));
            int h = Math.Max(600, Math.Min((int)(work.Height * 0.78), work.Height - 80));
            int x = work.Left + (work.Width - w) / 2;
            int y = work.Top + (work.Height - h) / 2;
            m_hwnd = Native.CreateWindowEx(0, CLASS_NAME, "Draw.io Diagram - OLE Editor",
                style, x, y, w, h, owner, IntPtr.Zero, Native.GetModuleHandle(null), IntPtr.Zero);
            if (m_hwnd == IntPtr.Zero && owner != IntPtr.Zero)
                m_hwnd = Native.CreateWindowEx(0, CLASS_NAME, "Draw.io Diagram - OLE Editor",
                    style, x, y, w, h, IntPtr.Zero, IntPtr.Zero, Native.GetModuleHandle(null), IntPtr.Zero);
            if (m_hwnd == IntPtr.Zero) throw new InvalidOperationException("CreateWindowEx failed");
            lock (s_byHwnd) s_byHwnd[m_hwnd] = this;
            if (s_icon != null)
            {
                Native.SendMessage(m_hwnd, Native.WM_SETICON, new IntPtr(Native.ICON_BIG), s_icon.Handle);
                Native.SendMessage(m_hwnd, Native.WM_SETICON, new IntPtr(Native.ICON_SMALL), s_icon.Handle);
            }
            Native.ShowWindow(m_hwnd, Native.SW_SHOW);
            DrainPendingControllers();
            Native.RECT client;
            if (Native.GetClientRect(m_hwnd, out client))
                InitWebView2(Math.Max(1, client.right - client.left), Math.Max(1, client.bottom - client.top));
            else InitWebView2(w, h);
            BringToFront(m_hwnd);
        }

        static void RegisterClass()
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
            // Static WndProc: every window created from this class dispatches through the same
            // callback and is routed to its own instance via s_byHwnd.
            s_wndProc = StaticWndProc;
            Native.WNDCLASS wc = new Native.WNDCLASS();
            wc.lpfnWndProc = Marshal.GetFunctionPointerForDelegate(s_wndProc);
            wc.hInstance = Native.GetModuleHandle(null);
            wc.hbrBackground = Native.GetSysColorBrush(5);
            wc.hIcon = s_icon != null ? s_icon.Handle : IntPtr.Zero;
            wc.lpszClassName = CLASS_NAME;
            Native.RegisterClass(ref wc);
            s_classRegistered = true;
        }

        static void BringToFront(IntPtr hwnd)
        {
            const uint SWP_NOMOVE = 0x0002, SWP_NOSIZE = 0x0001, SWP_SHOWWINDOW = 0x0040;
            Native.SetWindowPos(hwnd, new IntPtr(-1), 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE); // HWND_TOPMOST briefly
            Native.SetWindowPos(hwnd, new IntPtr(-2), 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_SHOWWINDOW); // HWND_NOTOPMOST
            Native.SetForegroundWindow(hwnd);
        }

        void InitWebView2(int w, int h)
        {
            try
            {
                m_controller = Program.WaitPumped(SharedEnvironment.CreateCoreWebView2ControllerAsync(m_hwnd));
                m_controller.Bounds = new System.Drawing.Rectangle(0, 0, w, h);
                m_controller.IsVisible = true;
                CoreWebView2 webview = m_controller.CoreWebView2;
                string webapp = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "webapp");
                OfflineWebView.Configure(webview, webapp);
                m_closeHandler = (s, e) => Program.PostSta(() => CloseIfOwner(m_owner));
                webview.WindowCloseRequested += m_closeHandler;
                m_bridge = new EmbedBridge(webview, m_owner, () => CloseIfOwner(m_owner));
                string url = "http://" + OfflineWebView.VirtualHost +
                    "/index.html?embed=1&proto=json&spin=1&ui=atlas&saveAndExit=1&lang=" +
                    EditorLanguage.ResolveSystem();
                Program.LogWrite("Navigating to " + url);
                webview.Navigate(url);
            }
            catch (Exception ex)
            {
                Program.LogWrite("WebView2 initialization failed (install Microsoft Edge WebView2 Evergreen Runtime if missing): " + ex);
                DetachResources();
                throw;
            }
        }

        static IntPtr StaticWndProc(IntPtr hWnd, uint msg, IntPtr wParam, IntPtr lParam)
        {
            EditorWindow w;
            lock (s_byHwnd) s_byHwnd.TryGetValue(hWnd, out w);
            if (w != null) return w.InstanceWndProc(hWnd, msg, wParam, lParam);
            return Native.DefWindowProc(hWnd, msg, wParam, lParam);
        }

        IntPtr InstanceWndProc(IntPtr hWnd, uint msg, IntPtr wParam, IntPtr lParam)
        {
            if (msg == Native.WM_PAINT)
            {
                Native.PAINTSTRUCT ps;
                Native.BeginPaint(hWnd, out ps);
                Native.EndPaint(hWnd, ref ps);
                return IntPtr.Zero;
            }
            if (msg == Native.WM_SIZE)
            {
                if (m_controller != null)
                {
                    int w = (int)(lParam.ToInt64() & 0xFFFF), h = (int)((lParam.ToInt64() >> 16) & 0xFFFF);
                    if (w > 0 && h > 0) m_controller.Bounds = new System.Drawing.Rectangle(0, 0, w, h);
                }
                return IntPtr.Zero;
            }
            if (msg == Native.WM_CLOSE)
            {
                if (m_forceClose)
                {
                    // Run close notifications before the window handle disappears so an
                    // immediate container re-activation cannot race the STA notification call.
                    if (!m_owner.IsWordContainer()) NotifyOwnerClosed();
                    return Native.DefWindowProc(hWnd, msg, wParam, lParam);
                }
                if (m_closePromptPending) return IntPtr.Zero;
                EmbedBridge bridge = m_bridge;
                if (bridge == null)
                {
                    if (!m_owner.IsWordContainer()) NotifyOwnerClosed();
                    return Native.DefWindowProc(hWnd, msg, wParam, lParam);
                }
                m_closePromptPending = true;
                // Safety net if the WebView2 script never answers.
                m_closeQueryTimer = new System.Threading.Timer(_ => Program.PostSta(() => {
                    if (!m_closePromptPending || !Native.IsWindow(hWnd)) return;
                    m_closePromptPending = false;
                    m_closeQueryTimer = null;
                    Program.LogWrite("Modified query timed out, closing editor");
                    ForceCloseWindow(hWnd);
                }), null, 5000, System.Threading.Timeout.Infinite);
                bridge.QueryModified(modified => Program.RunOnSta(() => {
                    Program.LogWrite("WM_CLOSE modified=" + modified + " hwnd=" + hWnd);
                    if (!m_closePromptPending || !Native.IsWindow(hWnd)) return;
                    m_closePromptPending = false;
                    if (m_closeQueryTimer != null) { m_closeQueryTimer.Dispose(); m_closeQueryTimer = null; }
                    if (!modified) { ForceCloseWindow(hWnd); return; }
                    string text = EditorLanguage.ClosePrompt();
                    int answer = Native.MessageBox(hWnd, text, "Draw.io Diagram",
                        Native.MB_YESNOCANCEL | Native.MB_ICONQUESTION);
                    if (answer == Native.IDYES)
                    {
                        // Save & Exit emits a deferred close; do not prompt a second time.
                        m_forceClose = true;
                        bridge.SaveAndExit();
                    }
                    else if (answer == Native.IDNO)
                    {
                        ForceCloseWindow(hWnd);
                    }
                }));
                return IntPtr.Zero;
            }
            if (msg == Native.WM_DESTROY)
            {
                Program.LogWrite("WM_DESTROY owner=" + m_owner.GetHashCode() + " hwnd=" + hWnd);
                if (m_closeQueryTimer != null) { m_closeQueryTimer.Dispose(); m_closeQueryTimer = null; }
                lock (s_byHwnd) s_byHwnd.Remove(hWnd);
                lock (s_windows)
                {
                    EditorWindow cur;
                    if (s_windows.TryGetValue(m_owner, out cur) && cur == this) s_windows.Remove(m_owner);
                }
                m_hwnd = IntPtr.Zero;
                if (m_ownerHwnd != IntPtr.Zero && Native.IsWindow(m_ownerHwnd))
                    Native.SetForegroundWindow(m_ownerHwnd);
                DetachResources();
                CoreWebView2Controller controller = m_controller;
                m_controller = null;
                QueueControllerClose(controller);
                // Force a fresh draw.io-exported vector preview when the editor exits,
                // regardless of whether the user used Save & Exit or just closed the window.
                if (m_owner.IsWordContainer())
                {
                    Program.PostSta(() => {
                        try { m_owner.ForceRefreshPreview(); }
                        catch (Exception ex) { Program.LogWrite("ForceRefreshPreview failed: " + ex.Message); }
                        try { m_owner.OnEditorClosed(); }
                        catch (Exception ex) { Program.LogWrite("OnEditorClosed failed: " + ex.Message); }
                    });
                }
                else if (!m_ownerClosedNotified)
                {
                    Program.PostSta(NotifyOwnerClosed);
                }
                Program.CheckExitNow();
                return IntPtr.Zero;
            }
            return Native.DefWindowProc(hWnd, msg, wParam, lParam);
        }
    }
}
