using System;
using System.Threading;
using System.Runtime.InteropServices;
using DrawioOleServer;

static class EditorTests
{
    [DllImport("user32.dll")] static extern bool IsWindow(IntPtr hWnd);
    public static int Run()
    {
        // RunOnSta called from the STA thread itself must not deadlock
        bool ran = false;
        int before = Thread.CurrentThread.ManagedThreadId;
        Program.RunOnSta(() => ran = true);
        RunTests.Assert(ran, "RunOnSta direct execution on STA thread");
        Console.WriteLine("  OK RunOnSta STA direct (thread " + before + ")");

        // Close editor via top-right X (WM_SYSCOMMAND/SC_CLOSE)
        DrawioOleObject obj = new DrawioOleObject();
        ((IOleObject)obj).DoVerb(Native.OLEIVERB_PRIMARY, IntPtr.Zero, null, 0, IntPtr.Zero, IntPtr.Zero);
        for (int i = 0; i < 100 && !EditorWindow.IsOpen(obj); i++) System.Threading.Thread.Sleep(100);
        RunTests.Assert(EditorWindow.IsOpen(obj), "Editor window opened");
        IntPtr hwnd = EditorWindow.GetHwnd(obj);
        Native.PostMessage(hwnd, 0x0112 /*WM_SYSCOMMAND*/, new IntPtr(0xF060 /*SC_CLOSE*/), IntPtr.Zero);
        var sw = System.Diagnostics.Stopwatch.StartNew();
        Native.MSG msg;
        while (EditorWindow.IsOpen(obj) && sw.ElapsedMilliseconds < 5000)
        {
            if (Native.PeekMessage(out msg, IntPtr.Zero, 0, 0, 1))
            {
                Native.TranslateMessage(ref msg);
                Native.DispatchMessage(ref msg);
            }
            else System.Threading.Thread.Sleep(5);
        }
        RunTests.Assert(!EditorWindow.IsOpen(obj), "Editor window should close on SC_CLOSE");
        RunTests.Assert(!IsWindow(hwnd), "Editor HWND should be destroyed");
        Console.WriteLine("  OK editor closes via SC_CLOSE");
        return 0;
    }
}
