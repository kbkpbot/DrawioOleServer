using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using Microsoft.Web.WebView2.Core;

namespace DrawioOleServer
{
    sealed class EmbedBridge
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
        })();";

        readonly CoreWebView2 m_webview;
        readonly DrawioOleObject m_owner;
        readonly Action m_close;
        readonly JavaScriptSerializer m_json = new JavaScriptSerializer();
        string m_xml;
        string m_svg;
        bool m_pendingExit;

        public EmbedBridge(CoreWebView2 webview, DrawioOleObject owner, Action close)
        {
            m_webview = webview;
            m_owner = owner;
            m_close = close;
            m_webview.WebMessageReceived += OnMessage;
            Program.WaitPumped(m_webview.AddScriptToExecuteOnDocumentCreatedAsync(SHIM));
        }

        public string CurrentXml { get { return m_xml; } }

        void Send(object action)
        {
            string text = m_json.Serialize(action);
            Program.LogWrite("-> editor: " + text.Substring(0, Math.Min(140, text.Length)));
            Program.RunOnSta(() => {
                try { m_webview.ExecuteScriptAsync("window.__oleHostSend(" + m_json.Serialize(text) + ")"); }
                catch (Exception ex) { Program.LogWrite("ExecuteScriptAsync error: " + ex.Message); }
            });
        }

        public void RequestInitialLoad(string xml)
        {
            m_xml = xml;
            Send(new { action = "load", xml = m_xml, autosave = 0, title = "diagram.drawio" });
        }

        void OnMessage(object sender, CoreWebView2WebMessageReceivedEventArgs e)
        {
            try
            {
                string json = e.TryGetWebMessageAsString();
                if (string.IsNullOrEmpty(json) || !json.StartsWith("{")) return;
                Program.LogWrite("<- editor: " + json.Substring(0, Math.Min(180, json.Length)));
                var dict = m_json.Deserialize<Dictionary<string, object>>(json);
                object evObj;
                if (!dict.TryGetValue("event", out evObj)) return;
                string ev = evObj as string;
                if (ev == "init") RequestInitialLoad(OleStorage.DefaultDiagramXml);
                else if (ev == "save")
                {
                    object xmlObj;
                    if (dict.TryGetValue("xml", out xmlObj) && xmlObj is string) m_xml = (string)xmlObj;
                    m_pendingExit = dict.ContainsKey("exit") && dict["exit"] is bool && (bool)dict["exit"];
                    Send(new { action = "export", format = "svg", spinKey = "saving" });
                }
                else if (ev == "export")
                {
                    object fmtObj, dataObj;
                    string fmt = dict.TryGetValue("format", out fmtObj) ? fmtObj as string : "";
                    string data = dict.TryGetValue("data", out dataObj) ? dataObj as string : null;
                    if (data != null && data.StartsWith("data:image/svg+xml;base64,"))
                    {
                        m_svg = System.Text.Encoding.UTF8.GetString(Convert.FromBase64String(data.Substring("data:image/svg+xml;base64,".Length)));
                        Send(new { action = "export", format = "png", scale = 2 });
                    }
                    else if (data != null && data.StartsWith("data:image/svg+xml"))
                    {
                        string txt = data.Substring(data.IndexOf(',') + 1);
                        m_svg = data.Contains(";base64") ? System.Text.Encoding.UTF8.GetString(Convert.FromBase64String(txt)) : Uri.UnescapeDataString(txt);
                        Send(new { action = "export", format = "png", scale = 2 });
                    }
                    else if (fmt == "png" && data != null && data.StartsWith("data:image/png;base64,"))
                    {
                        if (Environment.GetEnvironmentVariable("DRAWIO_OLE_TEST_AUTOSAVE") == "1" && m_svg != null)
                        {
                            m_svg = m_svg.Replace("Hello draw.io OLE", "Edited in OLE test");
                            m_xml = (m_xml ?? "").Replace("Hello draw.io OLE", "Edited in OLE test");
                        }
                        byte[] png = Convert.FromBase64String(data.Substring("data:image/png;base64,".Length));
                        m_owner.ApplyEditorResult(m_xml, m_svg, png);
                        Program.LogWrite("EDITOR SAVED: xml=" + (m_xml == null ? 0 : m_xml.Length) + " svg=" + (m_svg == null ? 0 : m_svg.Length) + " png=" + png.Length);
                        if (m_pendingExit) { m_pendingExit = false; m_close(); }
                    }
                }
                else if (ev == "load")
                {
                    Program.LogWrite("load event, test-autosave=" + Environment.GetEnvironmentVariable("DRAWIO_OLE_TEST_AUTOSAVE"));
                    if (Environment.GetEnvironmentVariable("DRAWIO_OLE_TEST_AUTOSAVE") == "1")
                    {
                        m_xml = (m_xml ?? "").Replace("Hello draw.io OLE", "Edited in OLE test");
                        Send(new { action = "export", format = "svg", spinKey = "saving" });
                    }
                }
                else if (ev == "exit") m_close();
            }
            catch (Exception ex) { Program.LogWrite("EmbedBridge error: " + ex); }
        }
    }
}
