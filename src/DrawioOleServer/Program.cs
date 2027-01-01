using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;

namespace DrawioOleServer
{
    static class Program
    {
        public delegate IntPtr WndProcDelegate(IntPtr hWnd, uint msg, IntPtr wParam, IntPtr lParam);
        public static Guid CLSID = new Guid("9C4A6E10-3B7D-4F25-8A91-2E6D5B8C0F13");
        const string STA_PUMP_CLASS = "DrawioOleStaPump";
        static IntPtr s_staPumpHwnd = IntPtr.Zero;
        static int s_staThreadId = -1;
        static int s_activeObjects = 0;
        static int s_lockCount = 0;
        static WndProcDelegate s_staPumpProc;
        static DrawioClassFactory s_classFactory;

        public static void LogWrite(string text) { Log.Write(text); }

        public static void WaitPumped(Task task)
        {
            Native.MSG msg;
            while (!task.IsCompleted)
            {
                if (Native.PeekMessage(out msg, IntPtr.Zero, 0, 0, 1))
                {
                    Native.TranslateMessage(ref msg);
                    Native.DispatchMessage(ref msg);
                }
                else Thread.Sleep(5);
            }
            task.GetAwaiter().GetResult();
        }

        public static T WaitPumped<T>(Task<T> task)
        {
            Native.MSG msg;
            while (!task.IsCompleted)
            {
                if (Native.PeekMessage(out msg, IntPtr.Zero, 0, 0, 1))
                {
                    Native.TranslateMessage(ref msg);
                    Native.DispatchMessage(ref msg);
                }
                else Thread.Sleep(5);
            }
            return task.GetAwaiter().GetResult();
        }

        public static void AddActiveObject(int delta)
        {
            Interlocked.Add(ref s_activeObjects, delta);
            CheckExitNow();
        }

        public static void AddLock(bool add)
        {
            Interlocked.Add(ref s_lockCount, add ? 1 : -1);
            CheckExitNow();
        }

        public const int IdleExitMs = 30000;
        const int IdleCheckMs = 5000;
        static Timer s_quitTimer;
        static long s_lastActivityTicks = DateTime.UtcNow.Ticks;

        public static void NoteActivity()
        {
            Interlocked.Exchange(ref s_lastActivityTicks, DateTime.UtcNow.Ticks);
        }

        public static bool ShouldQuitNow()
        {
            return ShouldQuitNowAt(DateTime.UtcNow.Ticks, Interlocked.Read(ref s_lastActivityTicks),
                Volatile.Read(ref s_lockCount), EditorWindow.ActiveWindowCount);
        }

        public static bool ShouldQuitNowAt(long nowTicks, long lastActivityTicks, int lockCount, int windowCount)
        {
            return lockCount == 0 && windowCount == 0 &&
                   nowTicks - lastActivityTicks >= TimeSpan.FromMilliseconds(IdleExitMs).Ticks;
        }

        public static void CheckExitNow()
        {
            if (Volatile.Read(ref s_staThreadId) < 0 || s_staPumpHwnd == IntPtr.Zero) return;
            // Idle-based delayed exit: containers may release object references without calling
            // IOleObject::Close, so refcounts alone cannot detect when the server is unused.
            // A single periodic timer polls ShouldQuitNow; NoteActivity only refreshes the
            // activity timestamp and never cancels the timer, so no exit check can be lost.
            if (Volatile.Read(ref s_lockCount) != 0 || EditorWindow.ActiveWindowCount != 0)
                NoteActivity();
        }

        static void InitStaPump()
        {
            s_staPumpProc = StaPumpWndProc;
            Native.WNDCLASS wc = new Native.WNDCLASS();
            wc.lpfnWndProc = Marshal.GetFunctionPointerForDelegate(s_staPumpProc);
            wc.hInstance = Native.GetModuleHandle(null);
            wc.lpszClassName = STA_PUMP_CLASS;
            Native.RegisterClass(ref wc);
            s_staPumpHwnd = Native.CreateWindowEx(0, STA_PUMP_CLASS, "StaPump", 0,
                0, 0, 0, 0, new IntPtr(-3), IntPtr.Zero, wc.hInstance, IntPtr.Zero);
            s_quitTimer = new Timer(_ => {
                if (ShouldQuitNow())
                    Native.PostMessage(s_staPumpHwnd, Native.WM_RUN_ON_STA, IntPtr.Zero, new IntPtr(-1));
            }, null, IdleCheckMs, IdleCheckMs);
        }

        static IntPtr StaPumpWndProc(IntPtr hWnd, uint msg, IntPtr wParam, IntPtr lParam)
        {
            if (msg == Native.WM_RUN_ON_STA)
            {
                if (lParam == new IntPtr(-1))
                {
                    // Final guard against the race where a new DoVerb arrived just as the timer fired
                    if (!ShouldQuitNow()) { CheckExitNow(); return IntPtr.Zero; }
                    Native.PostQuitMessage(0);
                    return IntPtr.Zero;
                }
                GCHandle h = GCHandle.FromIntPtr(lParam);
                var state = (Tuple<Action, ManualResetEventSlim>)h.Target;
                try
                {
                    try { state.Item1(); }
                    catch (Exception ex) { Log.Write("STA action exception: " + ex); }
                    finally { if (state.Item2 != null) state.Item2.Set(); }
                }
                finally { h.Free(); }
                return IntPtr.Zero;
            }
            return Native.DefWindowProc(hWnd, msg, wParam, lParam);
        }

        public static void PostSta(Action action)
        {
            if (s_staPumpHwnd == IntPtr.Zero) { action(); return; }
            GCHandle h = GCHandle.Alloc(Tuple.Create(action, (ManualResetEventSlim)null));
            if (!Native.PostMessage(s_staPumpHwnd, Native.WM_RUN_ON_STA, IntPtr.Zero, GCHandle.ToIntPtr(h)))
                h.Free();
        }

        public static void RunOnSta(Action action)
        {
            if (s_staThreadId == -1 && Thread.CurrentThread.GetApartmentState() == ApartmentState.STA) { action(); return; }
            // Test harnesses may not start the STA pump; execute directly there.
            if (s_staPumpHwnd == IntPtr.Zero) { action(); return; }
            if (Thread.CurrentThread.ManagedThreadId == s_staThreadId) { action(); return; }
            // The STA callback owns both the GCHandle and the wait event once PostMessage
            // succeeds. A timed-out caller must not free them while the message is still queued.
            var done = new ManualResetEventSlim(false);
            GCHandle h = GCHandle.Alloc(Tuple.Create(action, done));
            if (!Native.PostMessage(s_staPumpHwnd, Native.WM_RUN_ON_STA, IntPtr.Zero, GCHandle.ToIntPtr(h)))
            {
                h.Free();
                done.Dispose();
                throw new InvalidOperationException("PostMessage to STA pump failed");
            }
            if (!done.Wait(TimeSpan.FromSeconds(60)))
            {
                // The STA callback still owns done; dispose it once the queued action signals,
                // so a timed-out call never leaks a kernel wait handle.
                ThreadPool.QueueUserWorkItem(_ => {
                    try { done.Wait(); } catch { }
                    finally { done.Dispose(); }
                });
                throw new TimeoutException("STA action timed out");
            }
        }

        [STAThread]
        static int Main(string[] args)
        {
            Log.Write("=== EXE START pid=" + Process.GetCurrentProcess().Id + " args=" + string.Join(" ", args) + " ===");
            Native.SetProcessDPIAware();
            try
            {
                PreviewSelfCheck.VerifyDependencies();
                string webappIndex = System.IO.Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "webapp", "index.html");
                if (!System.IO.File.Exists(webappIndex))
                    throw new InvalidOperationException("Missing webapp/index.html: " + webappIndex);
            }
            catch (Exception ex)
            {
                Log.Write("Startup self-check failed (install Microsoft Edge WebView2 Evergreen Runtime if missing): " + ex);
                return 1;
            }
            try
            {
                using (var k = Microsoft.Win32.Registry.LocalMachine.OpenSubKey(
                    @"SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}"))
                    if (k == null) Log.Write("WARNING: WebView2 Evergreen Runtime not detected");
            }
            catch { }
            // OLE API functions (CreateOleAdviseHolder / CreateDataAdviseHolder) require
            // OleInitialize, not just CoInitializeEx.
            int hr = Native.OleInitialize(IntPtr.Zero);
            if (hr < 0) return hr;
            s_staThreadId = Thread.CurrentThread.ManagedThreadId;
            InitStaPump();
            CleanupWebView2Temp();
            uint reg;
            // Keep a strong managed reference to the class factory so its CCW cannot be
            // collected while COM still holds the registration.
            s_classFactory = new DrawioClassFactory();
            hr = Native.CoRegisterClassObject(ref CLSID, s_classFactory,
                Native.CLSCTX_LOCAL_SERVER, Native.REGCLS_MULTIPLEUSE, out reg);
            Log.Write("CoRegisterClassObject=0x" + hr.ToString("X8"));
            if (hr < 0) { Native.OleUninitialize(); return hr; }
            Native.MSG msg;
            while ((hr = Native.GetMessage(out msg, IntPtr.Zero, 0, 0)) > 0)
            {
                Native.TranslateMessage(ref msg);
                Native.DispatchMessage(ref msg);
            }
            Native.CoRevokeClassObject(reg);
            PreviewRenderer.Shutdown();
            EditorWindow.Shutdown();
            CleanupWebView2Temp();
            Native.OleUninitialize();
            Log.Write("=== EXE EXIT ===");
            Native.ExitProcess(0);
            return 0;
        }

        // WebView2 user-data folders are created per server pid and never reused.
        // Delete this process's folder and any stale folders whose owner pid is gone.
        static void CleanupWebView2Temp()
        {
            const string prefix = "drawio-ole-server-wv2-";
            int pid = Process.GetCurrentProcess().Id;
            try
            {
                string temp = System.IO.Path.GetTempPath();
                foreach (string dir in System.IO.Directory.EnumerateDirectories(temp, prefix + "*"))
                {
                    string name = System.IO.Path.GetFileName(dir);
                    int ownerPid;
                    if (!int.TryParse(name.Substring(prefix.Length), out ownerPid)) continue;
                    if (ownerPid == pid || !IsProcessAlive(ownerPid)) TryDeleteDirectory(dir);
                }
            }
            catch (Exception ex) { Log.Write("WebView2 temp cleanup failed: " + ex.Message); }
        }

        static bool IsProcessAlive(int pid)
        {
            try { using (Process p = Process.GetProcessById(pid)) return !p.HasExited; }
            catch { return false; }
        }

        static void TryDeleteDirectory(string dir)
        {
            for (int i = 0; i < 3; i++)
            {
                try { System.IO.Directory.Delete(dir, true); return; }
                catch (System.IO.DirectoryNotFoundException) { return; }
                catch
                {
                    if (i < 2) Thread.Sleep(100);
                }
            }
        }
    }

    static class Log
    {
        const long MaxLogBytes = 2 * 1024 * 1024;
        static readonly object s_lock = new object();
        static Mutex s_fileMutex;
        public static readonly string Path = System.IO.Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            @"DrawioOleServer\drawio-ole-server.log");
        public static void Write(string text)
        {
            try
            {
                lock (s_lock)
                {
                    if (s_fileMutex == null) s_fileMutex = new Mutex(false, @"Local\DrawioOleServerLog");
                    bool acquired = false;
                    try { acquired = s_fileMutex.WaitOne(1000); }
                    catch (AbandonedMutexException) { acquired = true; }
                    if (!acquired) return;
                    try
                    {
                        string dir = System.IO.Path.GetDirectoryName(Path);
                        if (!System.IO.Directory.Exists(dir)) System.IO.Directory.CreateDirectory(dir);
                        if (System.IO.File.Exists(Path) && new System.IO.FileInfo(Path).Length > MaxLogBytes)
                        {
                            string rotated = Path + ".1";
                            if (System.IO.File.Exists(rotated)) System.IO.File.Delete(rotated);
                            System.IO.File.Move(Path, rotated);
                        }
                        System.IO.File.AppendAllText(Path, DateTime.Now.ToString("HH:mm:ss.fff") + " ["
                            + System.Diagnostics.Process.GetCurrentProcess().Id + ":"
                            + Thread.CurrentThread.ManagedThreadId + "] " + text + "\r\n");
                    }
                    finally { s_fileMutex.ReleaseMutex(); }
                }
            }
            catch { }
        }
    }
}
