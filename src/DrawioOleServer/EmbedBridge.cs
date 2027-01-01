using System;
using System.Collections.Generic;
using System.Web.Script.Serialization;
using Microsoft.Web.WebView2.Core;

namespace DrawioOleServer
{
    sealed class EmbedBridge : IDisposable
    {
        const string SHIM = @"(function(){
            var host = { postMessage: function(m){ if (window.chrome && window.chrome.webview) window.chrome.webview.postMessage(m); } };
            try { Object.defineProperty(window,'parent',{value:host}); Object.defineProperty(window,'opener',{value:host}); }
            catch(e) { try { window.parent = host; window.opener = host; } catch(e2){} }
            var origAdd = window.addEventListener;
            window.addEventListener = function(type, fn, opts){
                if (type === 'message' && typeof fn === 'function')
                    return origAdd.call(window, type, function(e){
                        if (typeof e.data === 'string' && e.data.indexOf('""action""') >= 0) {
                            try { Object.defineProperty(e, 'source', { value: window.parent }); } catch(err){}
                        }
                        return fn.apply(this, arguments);
                    }, opts);
                return origAdd.apply(window, arguments);
            };
            window.__oleHostSend = function(s){ window.postMessage(s, '*'); };
            // Test hook: expose the EditorUi instance only when diagnostics are enabled.
            var __oleHookDone = false;
            var __oleInstallHook = function(){
                if (!__OLE_DIAG__ || __oleHookDone) return;
                if (window.EditorUi && EditorUi.prototype && typeof EditorUi.prototype.init == 'function') {
                    __oleHookDone = true;
                    var origInit = EditorUi.prototype.init;
                    EditorUi.prototype.init = function(){
                        window.__oleEditorUi = this;
                        return origInit.apply(this, arguments);
                    };
                }
            };
            if (__OLE_DIAG__) {
                window.addEventListener('error', function(e){
                    window.chrome.webview.postMessage(JSON.stringify({event:'jserror', message:String(e.message), lineno:e.lineno}));
                });
                window.addEventListener('unhandledrejection', function(e){
                    window.chrome.webview.postMessage(JSON.stringify({event:'jserror', message:'REJECTION:' + String(e.reason)}));
                });
                try { var __origConsoleError = console.error;
                    console.error = function(){
                        window.chrome.webview.postMessage(JSON.stringify({event:'jserror',
                            message:'CONSOLE:' + Array.prototype.join.call(arguments, ' ')}));
                        __origConsoleError.apply(console, arguments);
                    };
                } catch (e4) {}
            }
            // Production-safe close guard: keep the EditorUi instance in a closure (no global
            // test hook) so the native WM_CLOSE handler can ask whether the diagram is modified.
            var __oleUi = null, __oleHookInstalled = false;
            var __oleInstallCloseGuard = function(){
                if (__oleHookInstalled || !window.EditorUi || !EditorUi.prototype ||
                    typeof EditorUi.prototype.init != 'function') return;
                __oleHookInstalled = true;
                var origInit = EditorUi.prototype.init;
                EditorUi.prototype.init = function(){
                    __oleUi = this;
                    return origInit.apply(this, arguments);
                };
                // Narrow read-only/action hooks; the EditorUi instance stays private to the closure.
                window.__oleQueryModified = function(){
                    return !!( __oleUi && __oleUi.editor && __oleUi.editor.modified );
                };
                window.__oleSaveAndExit = function(){
                    if (__oleUi && __oleUi.actions) {
                        var save = __oleUi.actions.get('save');
                        if (save) save.funct(true);
                    }
                };
                // Hidden preview host can be laid out at a tiny zoom under DPI scaling
                // (view.scale=0.01), which makes draw.io's SVG export drop thin, curved
                // and dashed edges. Reset the view scale to 1 before exporting.
                window.__oleSetPreviewScale = function(s){
                    if (__oleUi && __oleUi.editor && __oleUi.editor.graph) {
                        var g = __oleUi.editor.graph;
                        g.getView().scale = s;
                        g.getView().revalidate();
                        g.refresh();
                    }
                };
            };
            window.addEventListener('DOMContentLoaded', __oleInstallHook, true);
            window.addEventListener('load', __oleInstallHook, true);
            window.addEventListener('DOMContentLoaded', __oleInstallCloseGuard, true);
            window.addEventListener('load', __oleInstallCloseGuard, true);
            setTimeout(__oleInstallHook, 0);
            setTimeout(__oleInstallCloseGuard, 0);
        })();";

        readonly CoreWebView2 m_webview;
        readonly DrawioOleObject m_owner;
        string m_initialXml;
        readonly Action m_close;
        readonly JavaScriptSerializer m_json = new JavaScriptSerializer();
        string m_xml;
        string m_svg;
        string m_lastSvg;
        byte[] m_lastPng;
        bool m_testPngOnly;
        readonly System.Threading.ManualResetEventSlim m_svgReady = new System.Threading.ManualResetEventSlim(false);
        readonly System.Threading.ManualResetEventSlim m_pngReady = new System.Threading.ManualResetEventSlim(false);
        System.Threading.Timer m_closeTimer;
        readonly System.Threading.ManualResetEventSlim m_loaded = new System.Threading.ManualResetEventSlim(false);

        static bool WaitPumped(System.Threading.ManualResetEventSlim ev, int timeoutMs)
        {
            var sw = System.Diagnostics.Stopwatch.StartNew();
            Native.MSG msg;
            try
            {
                while (!ev.IsSet && sw.ElapsedMilliseconds < timeoutMs)
                {
                    if (Native.PeekMessage(out msg, IntPtr.Zero, 0, 0, 1))
                    {
                        Native.TranslateMessage(ref msg);
                        Native.DispatchMessage(ref msg);
                    }
                    else System.Threading.Thread.Sleep(5);
                }
                return ev.IsSet;
            }
            catch (ObjectDisposedException) { return false; }
        }

        internal void WaitForLoad(int timeoutMs)
        {
            if (!WaitPumped(m_loaded, timeoutMs)) throw new TimeoutException("Editor load timed out");
        }
        bool m_pendingClose;
        bool m_testExportOnly;

        bool m_disposed;

        public EmbedBridge(CoreWebView2 webview, DrawioOleObject owner, Action close)
        {
            m_webview = webview;
            m_owner = owner;
            m_close = close;
            m_webview.WebMessageReceived += OnMessage;
            string shim = SHIM.Replace("__OLE_DIAG__",
                Environment.GetEnvironmentVariable("DRAWIO_OLE_DIAG") == "1" ? "true" : "false");
            Program.WaitPumped(m_webview.AddScriptToExecuteOnDocumentCreatedAsync(shim));
        }

        public void Dispose()
        {
            if (m_disposed) return;
            m_disposed = true;
            try { m_webview.WebMessageReceived -= OnMessage; } catch { }
            // Wake any waiter before disposing its event so no ObjectDisposedException races.
            try { m_loaded.Set(); } catch { }
            try { m_svgReady.Set(); } catch { }
            try { m_pngReady.Set(); } catch { }
            if (m_closeTimer != null) { m_closeTimer.Dispose(); m_closeTimer = null; }
            m_loaded.Dispose();
            m_svgReady.Dispose();
            m_pngReady.Dispose();
        }

        void Send(object action)
        {
            string text = m_json.Serialize(action);
            Program.LogWrite("-> editor: " + text.Substring(0, Math.Min(140, text.Length)));
            Program.RunOnSta(() => {
                try { m_webview.ExecuteScriptAsync("window.__oleHostSend(" + m_json.Serialize(text) + ")"); }
                catch (Exception ex) { Program.LogWrite("ExecuteScriptAsync error: " + ex.Message); }
            });
        }

        internal string ExecuteScript(string script)
        {
            string result = null;
            Program.RunOnSta(() => { result = Program.WaitPumped(m_webview.ExecuteScriptAsync(script)); });
            return result;
        }

        public void SetInitialXml(string xml) { m_initialXml = xml; }

        // Async query: never pump or block inside WM_CLOSE (pumping there can re-enter
        // OLE calls from the container and deadlock the cross-apartment STA/RPC loop).
        internal void QueryModified(Action<bool> callback)
        {
            m_webview.ExecuteScriptAsync("window.__oleQueryModified ? window.__oleQueryModified() : false")
                .ContinueWith(t => {
                    bool modified = false;
                    try { modified = string.Equals(t.Result, "true", StringComparison.OrdinalIgnoreCase); }
                    catch (Exception ex) { Program.LogWrite("QueryModified failed: " + ex.Message); }
                    Program.RunOnSta(() => callback(modified));
                });
        }

        internal void SaveAndExit()
        {
            try { m_webview.ExecuteScriptAsync("window.__oleSaveAndExit && window.__oleSaveAndExit()"); }
            catch (Exception ex) { Program.LogWrite("SaveAndExit failed: " + ex.Message); }
        }

        public void RequestInitialLoad(string xml)
        {
            m_loaded.Reset();
            m_xml = xml;
            Send(new { action = "load", xml = m_xml, autosave = 0, title = "diagram.drawio" });
        }

        internal string ExportSvg(int timeoutMs)
        {
            m_svgReady.Reset();
            m_testExportOnly = true;
            try
            {
                Program.WaitPumped(m_webview.ExecuteScriptAsync(
                    "window.__oleSetPreviewScale && window.__oleSetPreviewScale(1)"));
            }
            catch (Exception ex) { Program.LogWrite("SetPreviewScale failed: " + ex.Message); }
            Send(new { action = "export", format = "svg", spinKey = "saving" });
            if (!WaitPumped(m_svgReady, timeoutMs)) throw new TimeoutException("SVG export timed out");
            return m_lastSvg;
        }

        internal byte[] ExportPng(int timeoutMs)
        {
            m_pngReady.Reset();
            m_testPngOnly = true;
            Send(new { action = "export", format = "png", scale = 2 });
            if (!WaitPumped(m_pngReady, timeoutMs)) throw new TimeoutException("PNG export timed out");
            return m_lastPng;
        }

        void OnMessage(object sender, CoreWebView2WebMessageReceivedEventArgs e)
        {
            if (m_disposed) return;
            Program.NoteActivity();
            try
            {
                string json = e.TryGetWebMessageAsString();
                if (string.IsNullOrEmpty(json) || !json.StartsWith("{")) return;
                Program.LogWrite("<- editor: " + json.Substring(0, Math.Min(600, json.Length)));
                var dict = m_json.Deserialize<Dictionary<string, object>>(json);
                object evObj;
                if (!dict.TryGetValue("event", out evObj)) return;
                string ev = evObj as string;
                if (ev == "jserror") { Program.LogWrite("EDITOR JS ERROR: " + json); return; }
                if (ev == "init") RequestInitialLoad(m_initialXml ?? (m_owner != null ? m_owner.DiagramXml : OleStorage.DefaultDiagramXml));
                else if (ev == "load")
                {
                    ApplyBounds(dict);
                    m_loaded.Set();
                }
                else if (ev == "save")
                {
                    ApplyBounds(dict);
                    object xmlObj;
                    if (dict.TryGetValue("xml", out xmlObj) && xmlObj is string) m_xml = (string)xmlObj;
                    m_pendingClose = dict.ContainsKey("exit") && dict["exit"] is bool && (bool)dict["exit"];
                    Program.LogWrite("SAVE event exit=" + m_pendingClose);
                    Send(new { action = "export", format = "svg", spinKey = "saving" });
                }
                else if (ev == "export")
                {
                    object fmtObj, dataObj;
                    string fmt = dict.TryGetValue("format", out fmtObj) ? fmtObj as string : "";
                    string data = dict.TryGetValue("data", out dataObj) ? dataObj as string : null;
                    if (data != null && (data.StartsWith("data:image/svg+xml;base64,") || data.StartsWith("data:image/svg+xml")))
                    {
                        bool b64 = data.Contains(";base64");
                        string txt = data.Substring(data.IndexOf(',') + 1);
                        m_svg = b64 ? System.Text.Encoding.UTF8.GetString(Convert.FromBase64String(txt)) : Uri.UnescapeDataString(txt);
                        if (fmt == "svg" && m_testExportOnly)
                        {
                            m_testExportOnly = false;
                            m_lastSvg = m_svg;
                            m_svgReady.Set();
                        }
                        else Send(new { action = "export", format = "png", scale = 2 });
                    }
                    else if (fmt == "png" && data != null && data.StartsWith("data:image/png;base64,"))
                    {
                        byte[] png = Convert.FromBase64String(data.Substring("data:image/png;base64,".Length));
                        if (m_testPngOnly)
                        {
                            m_testPngOnly = false;
                            m_lastPng = png;
                            m_pngReady.Set();
                            return;
                        }
                        if (m_owner != null) m_owner.ApplyEditorResult(m_xml, m_svg, png, !m_pendingClose);
                        Program.LogWrite("EDITOR SAVED: xml=" + (m_xml == null ? 0 : m_xml.Length) +
                            " svg=" + (m_svg == null ? 0 : m_svg.Length) + " png=" + png.Length +
                            " deferNotify=" + m_pendingClose);
                        bool close = m_pendingClose;
                        m_pendingClose = false;
                        if (close)
                        {
                            // Save & Exit: let the container process OnDataChange/SaveObject and
                            // fetch the refreshed metafile before destroying the editor window.
                            // Keep a rooted reference: an unreferenced Timer can be GC'd before firing.
                            m_closeTimer = new System.Threading.Timer(_ => {
                                try { if (m_close != null) m_close(); }
                                catch (Exception ex) { Program.LogWrite("Deferred close failed: " + ex.Message); }
                            }, null, 100, System.Threading.Timeout.Infinite);
                        }
                    }
                }
                else if (ev == "exit")
                {
                    // draw.io's own Exit action already confirms discarding unsaved changes
                    // in its UI before posting this event.
                    m_close();
                }
            }
            catch (Exception ex) { Program.LogWrite("EmbedBridge error: " + ex); }
        }

        void ApplyBounds(Dictionary<string, object> dict)
        {
            if (m_owner == null) return;
            object boundsObj;
            if (!dict.TryGetValue("bounds", out boundsObj)) return;
            var bounds = boundsObj as Dictionary<string, object>;
            if (bounds == null) return;
            double w, h;
            if (TryNumber(bounds, "width", out w) && TryNumber(bounds, "height", out h))
                m_owner.UpdateContentExtentPx(w, h);
        }

        static bool TryNumber(Dictionary<string, object> dict, string key, out double value)
        {
            value = 0;
            object o;
            if (!dict.TryGetValue(key, out o) || o == null) return false;
            return double.TryParse(Convert.ToString(o, System.Globalization.CultureInfo.InvariantCulture),
                System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out value);
        }
    }
}
