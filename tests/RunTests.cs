using System;
using System.Reflection;

static class RunTests
{
    [System.Runtime.InteropServices.DllImport("kernel32.dll")]
    static extern void ExitProcess(uint uExitCode);
    [STAThread]
    static int Main(string[] args)
    {
        DrawioOleServer.Native.SetProcessDPIAware();
        DrawioOleServer.Native.OleInitialize(IntPtr.Zero);
        string suite = args.Length > 0 ? args[0] : "all";
        var map = new System.Collections.Generic.Dictionary<string, string> {
            { "com", "ComContract" }, { "storage", "StorageTests" },
            { "preview", "PreviewTests" }, { "editor", "EditorTests" }, { "file", "PersistFileTests" },
            { "reopen", "ReopenTests" }, { "realfile", "RealFileTests" }, { "editprop", "EditPropagationTests" },
            { "visual", "VisualTests" }, { "boundary", "BoundaryTests" }, { "comedge", "ComBoundaryTests" }
        };
        string[] names = suite == "all"
            ? new[] { "ComContract", "ComBoundaryTests", "BoundaryTests", "StorageTests", "PreviewTests", "EditorTests", "PersistFileTests", "ReopenTests", "EditPropagationTests" }
            : new[] { map.ContainsKey(suite) ? map[suite] : suite };
        int failed = 0;
        foreach (string name in names)
        {
            Type t = Assembly.GetExecutingAssembly().GetType(name);
            if (t == null) { Console.WriteLine("SKIP " + name + " (not yet written)"); continue; }
            Console.WriteLine("--- " + name + " ---");
            var m = t.GetMethod("Run", BindingFlags.Public | BindingFlags.Static);
            if (m == null) { Console.WriteLine("FAIL " + name + " (no Run method)"); failed++; continue; }
            object[] param = m.GetParameters().Length == 1
                ? new object[] { args.Length > 1 ? args[1] : null }
                : null;
            try
            {
                int rc = (int)m.Invoke(null, param);
                Console.WriteLine((rc == 0 ? "PASS " : "FAIL ") + name);
                failed += rc;
            }
            catch (Exception ex)
            {
                Exception inner = ex.InnerException ?? ex;
                Console.WriteLine("FAIL " + name + ": " + inner);
                failed++;
            }
        }
        DrawioOleServer.PreviewRenderer.Shutdown();
        DrawioOleServer.EditorWindow.Shutdown();
        Console.WriteLine(failed == 0 ? "ALL PASS" : ("FAILED " + failed));
        ExitProcess((uint)failed);
        return failed;
    }

    public static void Assert(bool cond, string message)
    {
        if (!cond) throw new Exception("ASSERT: " + message);
    }
}
