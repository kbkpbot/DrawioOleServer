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
        public int LayoutCalls;
        public int ShowWindowFalseCalls;
        public int SaveObject() { Interlocked.Increment(ref SaveCalls); return Native.S_OK; }
        public int GetMoniker(uint a, uint b, out IntPtr p) { p = IntPtr.Zero; return Native.E_NOTIMPL; }
        public int GetContainer(out IntPtr p) { p = IntPtr.Zero; return Native.E_NOTIMPL; }
        public int ShowObject() { return Native.S_OK; }
        public int OnShowWindow(int f)
        {
            if (f == 0) Interlocked.Increment(ref ShowWindowFalseCalls);
            return Native.S_OK;
        }
        public int RequestNewObjectLayout() { Interlocked.Increment(ref LayoutCalls); return Native.S_OK; }
    }

    sealed class Sink : IAdviseSink
    {
        public int ViewChanges;
        public int DataChanges;
        public int Saves;
        public int Closes;
        public int OnDataChange(ref Native.FORMATETC f, ref Native.STGMEDIUM m)
        {
            if (f.cfFormat == Native.CF_METAFILEPICT && m.tymed == Native.TYMED_MFPICT && m.union != IntPtr.Zero)
                Interlocked.Increment(ref DataChanges);
            // Sink owns the STGMEDIUM supplied by IDataAdviseHolder.
            Native.ReleaseStgMedium(ref m);
            return 0;
        }
        public int OnViewChange(uint aspect, int index) { Interlocked.Increment(ref ViewChanges); return 0; }
        public int OnRename(IntPtr pmk) { return 0; }
        public int OnSave() { Interlocked.Increment(ref Saves); return 0; }
        public int OnClose() { Interlocked.Increment(ref Closes); return 0; }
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
        // Editor close without an intervening NotifyChanged must still hide the object and
        // send OnClose for non-Word containers; Word must skip both to protect save-back.
        var closeObj = new DrawioOleObject();
        var closeSite = new Site();
        closeObj.SetClientSite(closeSite);
        var closeSink = new Sink();
        uint closeCookie;
        RunTests.Assert(((IOleObject)closeObj).SetHostNames("WPS Presentation", "DrawioOle.Document") == Native.S_OK,
            "SetHostNames WPS");
        IntPtr closeSinkUnknown = Marshal.GetIUnknownForObject(closeSink);
        RunTests.Assert(((IOleObject)closeObj).Advise(closeSink, out closeCookie) == Native.S_OK,
            "Advise WPS sink");
        Marshal.Release(closeSinkUnknown);
        closeObj.NotifyShowWindow(true);
        closeObj.OnEditorClosed();
        RunTests.Assert(closeSite.ShowWindowFalseCalls == 1,
            "OnEditorClosed sends OnShowWindow(false) without NotifyChanged (got " + closeSite.ShowWindowFalseCalls + ")");
        RunTests.Assert(closeSink.Closes == 1,
            "OnEditorClosed sends SendOnClose without NotifyChanged (got " + closeSink.Closes + ")");

        var wordObj = new DrawioOleObject();
        var wordSite = new Site();
        wordObj.SetClientSite(wordSite);
        var wordSink = new Sink();
        uint wordCookie;
        RunTests.Assert(((IOleObject)wordObj).SetHostNames("Microsoft Word", "Document") == Native.S_OK,
            "SetHostNames Word");
        IntPtr wordSinkUnknown = Marshal.GetIUnknownForObject(wordSink);
        RunTests.Assert(((IOleObject)wordObj).Advise(wordSink, out wordCookie) == Native.S_OK,
            "Advise Word sink");
        Marshal.Release(wordSinkUnknown);
        wordObj.NotifyShowWindow(true);
        wordObj.OnEditorClosed();
        RunTests.Assert(wordSite.ShowWindowFalseCalls == 0,
            "OnEditorClosed skips OnShowWindow(false) for Word");
        RunTests.Assert(wordSink.Closes == 0, "OnEditorClosed skips SendOnClose for Word");
        Console.WriteLine("  OK editor-close notifications distinguish Word vs non-Word containers");

        var obj = new DrawioOleObject();
        var site = new Site();
        obj.SetClientSite(site);
        var sink = new Sink();
        uint oleCookie, dataCookie;
        IntPtr sinkUnknown = Marshal.GetIUnknownForObject(sink);
        RunTests.Assert(((IOleObject)obj).Advise(sink, out oleCookie) == Native.S_OK,
            "IOleObject.Advise registered via IOleAdviseHolder");
        Native.FORMATETC mfFmt = new Native.FORMATETC {
            cfFormat = Native.CF_METAFILEPICT, dwAspect = Native.DVASPECT_CONTENT,
            lindex = -1, tymed = Native.TYMED_MFPICT
        };
        RunTests.Assert(((IDataObject)obj).DAdvise(ref mfFmt, 0, sinkUnknown, out dataCookie) == Native.S_OK,
            "IDataObject.DAdvise registered via IDataAdviseHolder");
        RunTests.Assert(((IViewObject2)obj).SetAdvise(Native.DVASPECT_CONTENT, 0, sinkUnknown) == Native.S_OK,
            "IViewObject2.SetAdvise registered view sink");
        Marshal.Release(sinkUnknown);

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
        RunTests.Assert(!obj.ExtentFromContainer, "Initial extent is content-derived");
        RunTests.Assert(obj.ContentExtent.cx != EditorCanvas.DefaultExtent.cx ||
            obj.ContentExtent.cy != EditorCanvas.DefaultExtent.cy,
            "Content extent derived from draw.io bounds: " + obj.ContentExtent.cx + "x" + obj.ContentExtent.cy);
        Native.SIZE containerSize = new Native.SIZE { cx = 20000, cy = 12000 };
        ((IOleObject)obj).SetExtent(Native.DVASPECT_CONTENT, ref containerSize);
        RunTests.Assert(obj.ExtentFromContainer && obj.Extent.cx == 20000,
            "Explicit container SetExtent is respected");
        RunTests.Assert(obj.ContentExtent.cx != 20000, "Natural content extent retained for aspect fit");
        obj.UpdateContentExtentPx(400, 300);
        RunTests.Assert(obj.Extent.cx != 20000 && obj.Extent.cx == obj.ContentExtent.cx,
            "Content edit restores content-adaptive extent");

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
        RunTests.Assert(sink.Saves > 0, "IOleAdviseHolder.SendOnSave delivered OnSave");
        RunTests.Assert(sink.DataChanges > 0, "IDataAdviseHolder sent refreshed CF_METAFILEPICT via OnDataChange");
        RunTests.Assert(sink.ViewChanges > 0, "IViewObject2 view sink received OnViewChange");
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

        // Reproduce the reported scenario: add a circle, then click "Save & Exit" (exit:true).
        int saveBefore = site.SaveCalls, dataBefore = sink.DataChanges, viewBefore = sink.ViewChanges;
        string addCircle = bridge2.ExecuteScript(
            "(function(){ try { var ui = window.__oleEditorUi, g = ui.editor.graph; " +
            "g.insertVertex(g.getDefaultParent(), 'circle-cell', 'Circle from editor', 520, 100, 90, 90, " +
            "'ellipse;whiteSpace=wrap;html=1;fillColor=#dae8fc;strokeColor=#6c8ebf;'); " +
            "setTimeout(function(){ ui.actions.get('saveAndExit').funct(); }, 0); " +
            "return 'ok'; } catch(e){ return 'ERR:' + e; } })()");
        RunTests.Assert(addCircle == "\"ok\"", "Circle added and saveAndExit invoked: " + addCircle);
        PumpUntil(() => !EditorWindow.IsOpen(obj), 20000);
        RunTests.Assert(!EditorWindow.IsOpen(obj), "Save & Exit closes editor");
        string exitedXml = obj.DiagramXml;
        RunTests.Assert(exitedXml.Contains("circle-cell") && exitedXml.Contains("ellipse;"),
            "Circle propagated to OLE XML on Save & Exit");
        RunTests.Assert(site.SaveCalls > saveBefore, "SaveObject called on Save & Exit");
        RunTests.Assert(sink.DataChanges == dataBefore + 1,
            "Exactly one refreshed metafile push on Save & Exit (got " + (sink.DataChanges - dataBefore) + ")");
        RunTests.Assert(sink.ViewChanges > viewBefore, "OnViewChange called on Save & Exit");
        Console.WriteLine("  OK add circle + Save & Exit propagates refreshed metafile and closes");

        RunTests.Assert(((IOleObject)obj).Unadvise(999999) != Native.S_OK, "IOleObject.Unadvise rejects unknown cookie");
        RunTests.Assert(((IDataObject)obj).DUnadvise(dataCookie) == Native.S_OK, "IDataObject.DUnadvise succeeds");
        ((IOleObject)obj).Close(0);
        RunTests.Assert(sink.Closes > 0, "IOleAdviseHolder.SendOnClose delivered OnClose");
        return 0;
    }
}
