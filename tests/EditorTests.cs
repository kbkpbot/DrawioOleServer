using System;
using System.Threading;
using DrawioOleServer;

static class EditorTests
{
    public static int Run()
    {
        // RunOnSta called from the STA thread itself must not deadlock
        bool ran = false;
        int before = Thread.CurrentThread.ManagedThreadId;
        Program.RunOnSta(() => ran = true);
        RunTests.Assert(ran, "RunOnSta direct execution on STA thread");
        Console.WriteLine("  OK RunOnSta STA direct (thread " + before + ")");
        return 0;
    }
}
