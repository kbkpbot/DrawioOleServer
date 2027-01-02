using System;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using Microsoft.Web.WebView2.Core;

namespace DrawioOleServer
{
    // Uses the bundled draw.io editor itself (hidden offscreen WebView2) to produce an exact
    // SVG preview for a diagram XML. No approximation of mxGraph shapes/edges is needed.
    static class PreviewRenderer
    {
        const string CLASS_NAME = "DrawioOlePreview";
        const uint WS_POPUP = 0x80000000;

        static Program.WndProcDelegate s_wndProc;
        static IntPtr s_hwnd;
        static CoreWebView2Controller s_controller;
        static EmbedBridge s_bridge;
        static bool s_ready;

        public static void Shutdown()
        {
            // Do not explicitly Close() the WebView2 controller at process exit: Chromium teardown
            // during CLR shutdown triggers a fast-fail (0xC0000409). OS reclaims resources on exit.
            if (s_controller != null) { try { OfflineWebView.Detach(s_controller.CoreWebView2); } catch { } }
            if (s_bridge != null) { s_bridge.Dispose(); s_bridge = null; }
            s_controller = null;
            s_hwnd = IntPtr.Zero;
            s_ready = false;
        }

        static void ResetFailedInit()
        {
            CoreWebView2Controller controller = s_controller;
            if (controller != null) OfflineWebView.Detach(controller.CoreWebView2);
            if (s_bridge != null) { s_bridge.Dispose(); s_bridge = null; }
            s_controller = null;
            if (controller != null)
            {
                CoreWebView2Controller captured = controller;
                Program.PostSta(() => { try { captured.Close(); } catch { } });
            }
            if (s_hwnd != IntPtr.Zero)
            {
                Native.DestroyWindow(s_hwnd);
                s_hwnd = IntPtr.Zero;
            }
            s_ready = false;
        }

        public static string RenderSvg(string xml, int timeoutMs)
        {
            string result = null;
            Program.RunOnSta(() =>
            {
                try
                {
                    Ensure(timeoutMs);
                    s_bridge.RequestInitialLoad(xml ?? OleStorage.DefaultDiagramXml);
                    s_bridge.WaitForLoad(timeoutMs);
                    result = s_bridge.ExportSvg(timeoutMs);
                }
                catch (Exception ex) { Program.LogWrite("PreviewRenderer error: " + ex.Message); }
            });
            return result;
        }

        public static bool RenderSvgAndPng(string xml, int timeoutMs, out string svg, out byte[] png)
        {
            string resultSvg = null;
            byte[] resultPng = null;
            Program.RunOnSta(() =>
            {
                try
                {
                    Ensure(timeoutMs);
                    s_bridge.RequestInitialLoad(xml ?? OleStorage.DefaultDiagramXml);
                    s_bridge.WaitForLoad(timeoutMs);
                    resultSvg = s_bridge.ExportSvg(timeoutMs);
                    resultPng = s_bridge.ExportPng(timeoutMs);
                }
                catch (Exception ex) { Program.LogWrite("PreviewRenderer error: " + ex.Message); }
            });
            svg = resultSvg;
            png = resultPng;
            return !string.IsNullOrEmpty(svg) && png != null && png.Length > 0;
        }

        static void Ensure(int timeoutMs)
        {
            if (s_ready) return;
            try
            {
                if (s_wndProc == null)
                {
                    s_wndProc = WndProc;
                    Native.WNDCLASS wc = new Native.WNDCLASS();
                    wc.lpfnWndProc = Marshal.GetFunctionPointerForDelegate(s_wndProc);
                    wc.hInstance = Native.GetModuleHandle(null);
                    wc.hbrBackground = Native.GetSysColorBrush(5);
                    wc.lpszClassName = CLASS_NAME;
                    Native.RegisterClass(ref wc);
                }
                s_hwnd = Native.CreateWindowEx(0, CLASS_NAME, "DrawioOlePreview", WS_POPUP,
                    -32000, -32000, 800, 600, IntPtr.Zero, IntPtr.Zero, Native.GetModuleHandle(null), IntPtr.Zero);
                if (s_hwnd == IntPtr.Zero) throw new InvalidOperationException("Preview host window failed");
                s_controller = Program.WaitPumped(EditorWindow.SharedEnvironment.CreateCoreWebView2ControllerAsync(s_hwnd));
                s_controller.Bounds = new Rectangle(0, 0, 800, 600);
                s_controller.IsVisible = true; // offscreen window: rendered by Chromium but never shown to user
                CoreWebView2 webview = s_controller.CoreWebView2;
                string webapp = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "webapp");
                OfflineWebView.Configure(webview, webapp);
                s_bridge = new EmbedBridge(webview, null, null);
                s_bridge.SetInitialXml(OleStorage.DefaultDiagramXml);
                webview.Navigate("http://" + OfflineWebView.VirtualHost +
                    "/index.html?embed=1&proto=json&spin=1&ui=atlas&lang=" +
                    EditorLanguage.ResolveSystem());
                s_bridge.WaitForLoad(timeoutMs);
                s_ready = true;
                Program.LogWrite("PreviewRenderer ready");
            }
            catch
            {
                ResetFailedInit();
                throw;
            }
        }

        static IntPtr WndProc(IntPtr hWnd, uint msg, IntPtr wParam, IntPtr lParam)
        {
            if (msg == 0x000F /*WM_PAINT*/)
            {
                Native.PAINTSTRUCT ps;
                Native.BeginPaint(hWnd, out ps);
                Native.EndPaint(hWnd, ref ps);
                return IntPtr.Zero;
            }
            return Native.DefWindowProc(hWnd, msg, wParam, lParam);
        }
    }
}
