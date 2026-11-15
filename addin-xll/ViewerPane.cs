// Task pane content: a status line above a WebView2 that shows the viewer page and relays its messages.
// Only pages from the server origin may load, and only their messages are accepted.
using System;
using System.Collections;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace KTechAddons
{
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDual)]
    public class ViewerPane : UserControl
    {
        readonly Panel statusStrip;          // label + reconnect button above the page
        readonly Label statusLabel;
        readonly Button reconnectButton;     // shown only while the pane's own error is displayed
        readonly WebView2 webView;
        readonly JavaScriptSerializer serializer = new JavaScriptSerializer { MaxJsonLength = int.MaxValue };
        Task initTask;
        string serverOrigin;   // e.g. "http://localhost:3002"; navigations and messages from elsewhere are refused
        string lastServerUrl;  // the address of the last navigation requested, kept for the reconnect button
        bool paneError;        // the status line holds the pane's own error (UI thread only); a successful navigation clears it
        volatile string[] features = new string[0];   // "features" of the last "ready" message
        volatile bool pageReady;                      // a "ready" came from the page now loaded (cleared by every navigation)

        // keyAttributes and features from the page's "ready" message (each null when the page did not send it).
        public event Action<string[], string[]> Ready;
        // Text of a "status" message from the page.
        public event Action<string> Status;
        // Raw JSON of a "picked" message from the page.
        public event Action<string> Picked;
        // Raw JSON of the page's answers to the Excel data requests: "colorized", "attributes", "checked", "cancelled", and of
        // its "update" request.
        public event Action<string> Colorized;
        public event Action<string> Attributes;
        public event Action<string> Checked;
        public event Action<string> Cancelled;
        public event Action<string> UpdateRequested;

        // True once the page now loaded has sent "ready"; false while a page loads (or after it died).
        public bool IsPageReady => pageReady;

        // Whether the last "ready" listed `feature` (an older server sends no features: false).
        public bool Supports(string feature) =>
            Array.FindIndex(features, f => string.Equals(f, feature, StringComparison.OrdinalIgnoreCase)) >= 0;

        // The server address of the last navigation started (null before the first one).
        public string ServerUrl { get; private set; }

        public ViewerPane()
        {
            webView = new WebView2 { Dock = DockStyle.Fill };
            statusLabel = new Label
            {
                Dock = DockStyle.Fill,
                AutoSize = false,
                Padding = new Padding(6, 4, 6, 4),
            };
            reconnectButton = new Button
            {
                Text = "Yeniden bağlan",
                Dock = DockStyle.Right,
                Width = 110,
                Visible = false,
            };
            reconnectButton.Click += async (s, e) => await ReconnectAsync();
            statusStrip = new Panel
            {
                Dock = DockStyle.Top,
                Height = 40,
                BackColor = Color.FromArgb(255, 248, 225),
                Visible = false,
            };
            // Docking runs from the last child to the first: the button takes the right edge, the label the rest.
            statusStrip.Controls.Add(statusLabel);
            statusStrip.Controls.Add(reconnectButton);
            // Likewise the strip takes the top and the WebView2 fills the rest.
            Controls.Add(webView);
            Controls.Add(statusStrip);
        }

        // Starts WebView2 on first use, then loads <serverUrl>/?addin=1&v=<add-in version>.  Never throws: failures are logged and shown.
        public async Task NavigateAsync(string serverUrl)
        {
            string target;
            pageReady = false;
            try
            {
                target = serverUrl.TrimEnd('/') + "/?addin=1&v=" + AddIn.Version;
                lastServerUrl = serverUrl;
                serverOrigin = OriginOf(serverUrl);
                ServerUrl = serverUrl;
                if (initTask == null) initTask = InitAsync();
                await initTask;
            }
            catch (Exception ex)
            {
                initTask = null;   // WebView2 did not start: let the next call try again
                ServerUrl = null;
                Fail("WebView2 başlatılamadı: ", ex);
                return;
            }
            OnUi(() =>
            {
                try
                {
                    Log.Write("navigate " + target);
                    webView.CoreWebView2.Navigate(target);
                }
                catch (Exception ex)
                {
                    ServerUrl = null;
                    Fail("Sayfa yüklenemedi: ", ex);
                }
            });
        }

        // Sends a ready-made JSON message ({ "type": "show", "rows": [...] }) to the page.
        public void PostShow(string json) => PostJson(json, "show");

        // Serialises `message` (a dictionary with "type") and sends it to the page.
        public void Post(object message)
        {
            var json = serializer.Serialize(message);
            var dict = message as IDictionary<string, object>;
            object type = null;
            if (dict != null) dict.TryGetValue("type", out type);
            PostJson(json, Convert.ToString(type) ?? "message");
        }

        void PostJson(string json, string what)
        {
            OnUi(() =>
            {
                try
                {
                    if (webView.CoreWebView2 == null)
                    {
                        Log.Write(what + " dropped: webview not ready");
                        return;
                    }
                    webView.CoreWebView2.PostWebMessageAsJson(json);
                }
                catch (Exception ex)
                {
                    Fail("İleti gönderilemedi: ", ex);
                }
            });
        }

        // Shows a status line above the page; empty text hides it.
        public void ShowStatus(string text) => SetStatus(text, false);

        // The pane's own failure: shown like a status, and cleared by the next successful navigation.
        void ShowError(string text) => SetStatus(text, true);

        void SetStatus(string text, bool error)
        {
            OnUi(() =>
            {
                paneError = error && !string.IsNullOrEmpty(text);
                statusLabel.Text = text ?? "";
                statusStrip.Visible = !string.IsNullOrEmpty(text);
                reconnectButton.Visible = paneError;
            });
        }

        // The button: navigates to the last server address again.  A WebView2 whose browser process has exited is not re-created here.
        // Runs from an async void click handler, so nothing may escape it.
        async Task ReconnectAsync()
        {
            try
            {
                var url = lastServerUrl;
                if (url == null) return;
                Log.Write("reconnect " + url);
                await NavigateAsync(url);
            }
            catch (Exception ex)
            {
                Log.Write("reconnect failed " + ex.Message + " [" + ex.GetType().FullName + "]");
                ShowError("Yeniden bağlanılamadı: " + ex.Message);
            }
        }

        async Task InitAsync()
        {
            var dataFolder = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "K-Tech_addons", "WebView2");
            var env = await CoreWebView2Environment.CreateAsync(null, dataFolder);
            await webView.EnsureCoreWebView2Async(env);
            var core = webView.CoreWebView2;
            core.NavigationStarting += OnNavigationStarting;
            core.NavigationCompleted += OnNavigationCompleted;
            core.WebMessageReceived += OnWebMessageReceived;
            core.NewWindowRequested += OnNewWindowRequested;
            core.ProcessFailed += OnProcessFailed;
            Log.Write("webview started " + env.BrowserVersionString);
        }

        // Only a failure that leaves the page dead is shown; the others (GPU, utility, a frame's renderer, ...) are restarted
        // by WebView2 itself and only logged.
        void OnProcessFailed(object sender, CoreWebView2ProcessFailedEventArgs e)
        {
            Log.Write("webview process failed " + e.ProcessFailedKind);
            var kind = e.ProcessFailedKind;
            if (kind == CoreWebView2ProcessFailedKind.BrowserProcessExited
                || kind == CoreWebView2ProcessFailedKind.RenderProcessExited
                || kind == CoreWebView2ProcessFailedKind.RenderProcessUnresponsive)
            {
                pageReady = false;
                ShowError("Görüntüleyici çöktü: " + kind);
            }
        }

        void OnNavigationStarting(object sender, CoreWebView2NavigationStartingEventArgs e)
        {
            try
            {
                if (IsServerOrigin(OriginOf(e.Uri)))
                {
                    pageReady = false;   // a new page loads: it sends its own "ready"
                    return;
                }
                e.Cancel = true;
                Log.Write("blocked navigation " + e.Uri);
            }
            catch (Exception ex)
            {
                e.Cancel = true;
                Log.Write("blocked navigation " + e.Uri + " (" + ex.Message + ")");
            }
        }

        // Pop-up windows (window.open, target=_blank) never open: a server page loads in the pane itself, any other is blocked.
        void OnNewWindowRequested(object sender, CoreWebView2NewWindowRequestedEventArgs e)
        {
            try
            {
                e.Handled = true;
                if (IsServerOrigin(OriginOf(e.Uri)))
                {
                    Log.Write("window in pane " + e.Uri);
                    webView.CoreWebView2.Navigate(e.Uri);
                    return;
                }
                Log.Write("blocked window " + e.Uri);
            }
            catch (Exception ex)
            {
                e.Handled = true;
                Log.Write("blocked window " + e.Uri + " (" + ex.Message + ")");
            }
        }

        void OnNavigationCompleted(object sender, CoreWebView2NavigationCompletedEventArgs e)
        {
            try
            {
                var uri = webView.CoreWebView2.Source;
                if (e.IsSuccess)
                {
                    Log.Write("navigated " + uri);
                    if (paneError) ShowStatus("");   // a recovered failure; the page's own status line is left alone
                    return;
                }
                Log.Write("navigation failed " + e.WebErrorStatus + " " + uri);
                if (e.WebErrorStatus != CoreWebView2WebErrorStatus.OperationCanceled)
                    ShowError("Sayfa yüklenemedi: " + e.WebErrorStatus);
            }
            catch (Exception ex)
            {
                Fail("Sayfa yüklenemedi: ", ex);
            }
        }

        void OnWebMessageReceived(object sender, CoreWebView2WebMessageReceivedEventArgs e)
        {
            try
            {
                if (!IsFromServer(e.Source))
                {
                    Log.Write("ignored message from " + e.Source);
                    return;
                }
                var json = e.WebMessageAsJson;
                var message = serializer.DeserializeObject(json) as Dictionary<string, object>;
                if (message == null) return;
                switch (Field(message, "type") as string)
                {
                    case "ready":
                        features = Strings(Field(message, "features")) ?? new string[0];
                        pageReady = true;
                        Log.Write("ready (features: " + string.Join(",", features) + ")");
                        Ready?.Invoke(Strings(Field(message, "keyAttributes")), features);
                        break;
                    case "status":
                        var text = Convert.ToString(Field(message, "text")) ?? "";
                        Log.Write("status " + text);
                        ShowStatus(text);
                        Status?.Invoke(text);
                        break;
                    case "picked":
                        Log.Write("picked");
                        Picked?.Invoke(json);
                        break;
                    case "colorized":
                        Log.Write("colorized");
                        Colorized?.Invoke(json);
                        break;
                    case "attributes":
                        Log.Write("attributes");
                        Attributes?.Invoke(json);
                        break;
                    case "checked":
                        Log.Write("checked");
                        Checked?.Invoke(json);
                        break;
                    case "cancelled":
                        Log.Write("cancelled " + Convert.ToString(Field(message, "of")));
                        Cancelled?.Invoke(json);
                        break;
                    case "update":
                        Log.Write("update requested");
                        UpdateRequested?.Invoke(json);
                        break;
                }
            }
            catch (Exception ex)
            {
                Log.Write("webview error " + ex.Message);
            }
        }

        // A message source is accepted when it is the server origin itself or a page under it.
        bool IsFromServer(string source)
        {
            if (serverOrigin == null || source == null) return false;
            return string.Equals(source, serverOrigin, StringComparison.OrdinalIgnoreCase)
                || source.StartsWith(serverOrigin + "/", StringComparison.OrdinalIgnoreCase);
        }

        bool IsServerOrigin(string origin) =>
            serverOrigin != null && string.Equals(origin, serverOrigin, StringComparison.OrdinalIgnoreCase);

        static string OriginOf(string url) => new Uri(url).GetLeftPart(UriPartial.Authority);

        static object Field(Dictionary<string, object> message, string name)
        {
            object value;
            return message.TryGetValue(name, out value) ? value : null;
        }

        // JSON array of strings -> string[]; anything else -> null.
        static string[] Strings(object value)
        {
            var items = value as IEnumerable;
            if (items == null || value is string) return null;
            var list = new List<string>();
            foreach (var item in items) list.Add(Convert.ToString(item));
            return list.ToArray();
        }

        // Logs the failure and shows it after `prefix`: "WebView2 başlatılamadı: " (the runtime did not start), "Sayfa yüklenemedi: "
        // (navigation) or "İleti gönderilemedi: " (a message to the page).
        void Fail(string prefix, Exception ex)
        {
            Log.Write("webview error " + ex.Message + " [" + ex.GetType().FullName + "]");
            ShowError(prefix + ex.Message);
        }

        // Runs the action on the pane's UI thread (WebView2 and WinForms controls are bound to it).
        void OnUi(Action action)
        {
            if (IsDisposed) return;
            if (InvokeRequired) BeginInvoke(action);
            else action();
        }
    }
}
