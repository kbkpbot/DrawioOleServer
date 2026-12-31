using System;
using System.Threading;
using System.Runtime.InteropServices;
using DrawioOleServer;

// End-to-end test of editing inside the real draw.io WebView2 editor and
// verifying propagation to the OLE object's XML, vector preview and container sinks.
static class EditPropagationTests
{
    sealed class Site : IOleClientSite
    {
        public int SaveCalls;
        public int SaveObject() { Interlocked.Increment(ref SaveCalls); return Native.S_OK; }
        public int GetMoniker(uint a, uint b, out IntPtr p) { p = IntPtr.Zero; return Native.E_NOTIMPL; }
        public int GetContainer(out IntPtr p) { p = IntPtr.Zero; return Native.E_NOTIMPL; }
        public int ShowObject() { return Native.S_OK; }
        public int OnShowWindow(int f) { return Native.S_OK; }
        public int RequestNewObjectLayout() { return Native.S_OK; }
    }

    sealed class Sink : IAdviseSink
    {
        public int ViewChanges;
        public int OnDataChange(ref Native.FORMATETC f, ref Native.STGMEDIUM m) { return 0; }
        public int OnViewChange(uint aspect, int index) { Interlocked.Increment(ref ViewChanges); return 0; }
        public int OnRename(IntPtr pmk) { return 0; }
        public int OnSave() { return 0; }
        public int OnClose() { return 0; }
    }

    static void PumpUntil(Func<bool> cond, int timeoutMs)
    {
        var sw = System.Diagnostics.Stopwatch.StartNew();
        Native.MSG msg;
        while (!cond() && sw.ElapsedMilliseconds < timeoutMs)
        {
            if (Native.PeekMessage(out msg, IntPtr.Zero, 0, 0, 1))
            {
                Native.TranslateMessage(ref msg);
                Native.DispatchMessage(ref msg);
            }
            else Thread.Sleep(5);
        }
    }

    static bool SameBytes(byte[] a, byte[] b)
    {
        if (a == null || b == null || a.Length != b.Length) return false;
        for (int i = 0; i < a.Length; i++) if (a[i] != b[i]) return false;
        return true;
    }

    public static int Run()
    {
        var obj = new DrawioOleObject();
        var site = new Site();
        obj.SetClientSite(site);
        var sink = new Sink();
        uint cookie;
        ((IOleObject)obj).Advise(sink, out cookie);

        byte[] beforeEmf = obj.VectorPreviewEmf;
        ((IOleObject)obj).DoVerb(Native.OLEIVERB_PRIMARY, IntPtr.Zero, null, 0, IntPtr.Zero, IntPtr.Zero);
        PumpUntil(() => EditorWindow.IsOpen(obj), 15000);
        RunTests.Assert(EditorWindow.IsOpen(obj), "Editor opened");
        EmbedBridge bridge = EditorWindow.GetBridge(obj);
        RunTests.Assert(bridge != null, "Embed bridge available");
        bridge.WaitForLoad(25000);

        string hook = bridge.ExecuteScript(
            "typeof window.__oleEditorUi === 'object' && !!window.__oleEditorUi.editor");
        RunTests.Assert(hook == "true", "EditorUi test hook available");

        const string editScript = @"(function(){
            try {
            var ui = window.__oleEditorUi, g = ui.editor.graph, m = g.model;
            m.beginUpdate();
            try {
                var cells = m.getChildVertices(g.getDefaultParent()), orig = null;
                for (var i = 0; i < cells.length; i++)
                    if ((m.getValue(cells[i]) || '').indexOf('Hello draw.io OLE') >= 0) orig = cells[i];
                if (!orig) throw new Error('Initial cell not found');
                m.setValue(orig, 'Modified in OLE test');
                m.setStyle(orig, 'rounded=1;whiteSpace=wrap;html=1;fillColor=#d5e8d4;strokeColor=#82b366;');
                g.insertVertex(g.getDefaultParent(), 'added-cell', 'Added in OLE test', 340, 100, 180, 60,
                    'rounded=1;whiteSpace=wrap;html=1;fillColor=#ffe6cc;strokeColor=#d79b00;');
                var tmp = g.insertVertex(g.getDefaultParent(), 'deleted-cell', 'To be deleted', 340, 200, 180, 60,
                    'rounded=1;whiteSpace=wrap;html=1;fillColor=#f8cecc;strokeColor=#b85450;');
                m.remove(tmp);
            } finally { m.endUpdate(); }
            return m.getChildVertices(g.getDefaultParent()).length;
            } catch (err) { return 'ERR:' + err; }
        })()";
        string editResult = bridge.ExecuteScript(editScript);
        Console.WriteLine("  graph after modify/add/delete cell count: " + editResult);
        RunTests.Assert(editResult == "2", "Graph edit applied (2 cells remain)");

        // Invoke the real embed Save action (same action as Ctrl+S / Save button).
        bridge.ExecuteScript("window.__oleEditorUi.actions.get('save').funct(); 1");

        // WebView2 async export callbacks require the host STA message loop to be pumped.
        PumpUntil(() => {
            string x = obj.DiagramXml;
            return x.Contains("Modified in OLE test") && x.Contains("Added in OLE test") &&
                   obj.MetafilePictWmf != null && obj.MetafilePictWmf.Length > 0;
        }, 20000);
        string xml = obj.DiagramXml;
        RunTests.Assert(xml.Contains("Modified in OLE test"), "Modified shape propagated to OLE XML");
        RunTests.Assert(xml.Contains("Added in OLE test"), "Added shape propagated to OLE XML");
        RunTests.Assert(!xml.Contains("To be deleted"), "Deleted shape absent from OLE XML");
        RunTests.Assert(!xml.Contains("Hello draw.io OLE"), "Original label replaced");
        RunTests.Assert(site.SaveCalls > 0, "IOleClientSite.SaveObject called");
        RunTests.Assert(sink.ViewChanges > 0, "IAdviseSink.OnViewChange called");
        RunTests.Assert(obj.VectorPreviewEmf != null && obj.VectorPreviewEmf.Length > 0, "EMF preview generated");
        RunTests.Assert(obj.MetafilePictWmf != null && obj.MetafilePictWmf.Length > 0, "WMF preview generated");
        RunTests.Assert(!SameBytes(beforeEmf, obj.VectorPreviewEmf), "Vector preview refreshed after edit");
        Console.WriteLine("  OK modify/add/delete propagate to XML, EMF/WMF and container notifications");

        // Close via X and reopen: edited content must reload in the editor.
        IntPtr hwnd = EditorWindow.GetHwnd(obj);
        Native.PostMessage(hwnd, 0x0112, new IntPtr(0xF060), IntPtr.Zero);
        PumpUntil(() => !EditorWindow.IsOpen(obj), 8000);
        RunTests.Assert(!EditorWindow.IsOpen(obj), "Editor closes via X after save");

        ((IOleObject)obj).DoVerb(Native.OLEIVERB_PRIMARY, IntPtr.Zero, null, 0, IntPtr.Zero, IntPtr.Zero);
        PumpUntil(() => EditorWindow.IsOpen(obj), 15000);
        RunTests.Assert(EditorWindow.IsOpen(obj), "Editor reopens after save+close");
        EmbedBridge bridge2 = EditorWindow.GetBridge(obj);
        RunTests.Assert(bridge2 != null, "Reopened embed bridge available");
        bridge2.WaitForLoad(25000);
        string reloaded = bridge2.ExecuteScript(
            "(function(){ var ui = window.__oleEditorUi, m = ui.editor.graph.model; " +
            "return m.getChildVertices(ui.editor.graph.getDefaultParent()).map(function(c){return m.getValue(c);}).join('|'); })()");
        RunTests.Assert(reloaded.Contains("Modified in OLE test") && reloaded.Contains("Added in OLE test") &&
            !reloaded.Contains("To be deleted"), "Edited graph reloaded in editor: " + reloaded);
        Console.WriteLine("  OK edits persist across close/reopen");

        ((IOleObject)obj).Close(0);
        ((IOleObject)obj).Unadvise(cookie);
        return 0;
    }
}
