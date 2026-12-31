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

        // Reopen the same object after closing via X, with modified content
        string modXml = obj.DiagramXml.Replace("Hello draw.io OLE", "Reopened Diagram");
        obj.SimulateEditorSave(modXml);
        ((IOleObject)obj).DoVerb(Native.OLEIVERB_PRIMARY, IntPtr.Zero, null, 0, IntPtr.Zero, IntPtr.Zero);
        for (int i = 0; i < 50 && !EditorWindow.IsOpen(obj); i++) System.Threading.Thread.Sleep(100);
        RunTests.Assert(EditorWindow.IsOpen(obj), "Editor should reopen on second DoVerb(PRIMARY)");
        RunTests.Assert(obj.DiagramXml.Contains("Reopened Diagram"), "Modified XML preserved after close/reopen");
        IntPtr hwnd2 = EditorWindow.GetHwnd(obj);
        Native.PostMessage(hwnd2, 0x0112, new IntPtr(0xF060), IntPtr.Zero);
        sw.Restart();
        while (EditorWindow.IsOpen(obj) && sw.ElapsedMilliseconds < 5000)
        {
            if (Native.PeekMessage(out msg, IntPtr.Zero, 0, 0, 1))
            {
                Native.TranslateMessage(ref msg);
                Native.DispatchMessage(ref msg);
            }
            else System.Threading.Thread.Sleep(5);
        }
        RunTests.Assert(!EditorWindow.IsOpen(obj), "Second editor closes via SC_CLOSE");
        Console.WriteLine("  OK modified object closes and reopens");

        // Idle-exit decision: no premature quit while active, quit after IdleExitMs of inactivity
        long now = DateTime.UtcNow.Ticks;
        long ms = TimeSpan.TicksPerSecond;
        RunTests.Assert(!Program.ShouldQuitNowAt(now, now - 29 * ms, 0, 0), "No quit before idle delay");
        RunTests.Assert(Program.ShouldQuitNowAt(now, now - 31 * ms, 0, 0), "Quit after idle delay");
        RunTests.Assert(!Program.ShouldQuitNowAt(now, now - 60 * ms, 1, 0), "No quit while locked");
        RunTests.Assert(!Program.ShouldQuitNowAt(now, now - 60 * ms, 0, 1), "No quit while editor open");
        Console.WriteLine("  OK idle-exit decision logic");

        // Editor language follows the Windows display language, mapped to bundled draw.io locales.
        RunTests.Assert(EditorLanguage.Resolve("zh-CN") == "zh", "zh-CN maps to zh");
        RunTests.Assert(EditorLanguage.Resolve("zh-SG") == "zh", "zh-SG maps to zh");
        RunTests.Assert(EditorLanguage.Resolve("zh-TW") == "zh-tw", "zh-TW maps to zh-tw");
        RunTests.Assert(EditorLanguage.Resolve("zh-HK") == "zh-tw", "zh-HK maps to zh-tw");
        RunTests.Assert(EditorLanguage.Resolve("zh-Hant-TW") == "zh-tw", "zh-Hant maps to zh-tw");
        RunTests.Assert(EditorLanguage.Resolve("pt-BR") == "pt-br", "pt-BR maps to pt-br");
        RunTests.Assert(EditorLanguage.Resolve("de-DE") == "de", "de-DE maps to de");
        RunTests.Assert(EditorLanguage.Resolve("ja-JP") == "ja", "ja-JP maps to ja");
        RunTests.Assert(EditorLanguage.Resolve("nb-NO") == "no", "nb-NO maps to no");
        RunTests.Assert(EditorLanguage.Resolve("xx-YY") == "en", "unsupported culture falls back to en");
        RunTests.Assert(EditorLanguage.Resolve("") == "en", "empty culture falls back to en");
        Console.WriteLine("  OK editor language mapping (system=" + EditorLanguage.SystemCultureName +
            " -> " + EditorLanguage.ResolveSystem() + ")");
        return 0;
    }
}
