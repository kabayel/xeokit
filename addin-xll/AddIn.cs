// Excel-DNA entry point: Excel calls AutoOpen when the XLL loads and AutoClose when it is removed.
// Owns the add-in lifecycle and the single viewer task pane (PaneHost), and wires Excel's events and the pane's events to
// ExcelLink, which does the work.
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using Excel = Microsoft.Office.Interop.Excel;

namespace KTechAddons
{
    public class AddIn : IExcelAddIn
    {
        // Kept in fields so the COM event sinks stay alive and can be removed in AutoClose.
        static Excel.Application app;
        static Excel.AppEvents_SheetSelectionChangeEventHandler onSelectionChange;
        static Excel.AppEvents_WorkbookActivateEventHandler onWorkbookActivate;
        static Excel.AppEvents_WorkbookOpenEventHandler onWorkbookOpen;
        static Excel.AppEvents_SheetChangeEventHandler onSheetChange;
        static Excel.AppEvents_SheetCalculateEventHandler onSheetCalculate;
        static Excel.AppEvents_WorkbookBeforeCloseEventHandler onWorkbookBeforeClose;
        static ExcelLink link;              // bound to the current pane
        static ViewerPane linkedPane;
        static Action<string[], string[]> onReady;
        static Action<string> onPicked;
        static Action<string> onColorized;
        static Action<string> onAttributes;
        static Action<string> onChecked;
        static Action<string> onCancelled;
        static Action<string> onUpdate;
        static PendingRun pending;          // a ribbon request waiting for the page's "ready" (the latest one only)

        sealed class PendingRun
        {
            public string Feature;
            public Action<ExcelLink> Action;
            public ViewerPane Pane;
        }
        // Workbooks (FullName, or Name while unsaved) whose Ayarlar sheet has opened the pane once in this Excel session.
        static readonly HashSet<string> autoShown = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        // The add-in version (AssemblyVersion without the build number), e.g. "1.1.0": shown in the ribbon and sent to the
        // viewer page, which tells the user when the server offers a newer package.
        public static string Version => typeof(AddIn).Assembly.GetName().Version.ToString(3);

        public void AutoOpen()
        {
            Log.Write("AutoOpen " + Version);
            PinWebView2Loader();
            Guard("events", SubscribeExcel);
            PaneHost.PaneCreated += OnPaneCreated;
            // The pane needs an Excel window, so it is created once Excel is ready for macros.  A workbook opened together
            // with Excel may already be open here (its WorkbookOpen came before the subscription), so look at it as well.
            ExcelAsyncUtil.QueueAsMacro(() => Guard("startup", () =>
            {
                var wb = ActiveWorkbook();
                if (wb != null && ExcelLink.HasSettingsSheet(wb)) AutoShowWorkbook(WorkbookKey(wb));
                if (Settings.AutoShow && !PaneHost.IsVisible) PaneHost.Show();
            }));
        }

        public void AutoClose()
        {
            Log.Write("AutoClose");
            Guard("events", UnsubscribeExcel);
            PaneHost.PaneCreated -= OnPaneCreated;
            UnbindPane();
            PaneHost.Close();
        }

        static void SubscribeExcel()
        {
            app = (Excel.Application)ExcelDnaUtil.Application;
            onSelectionChange = (sh, target) => Guard("selection", () => link?.OnSelectionChange(sh as Excel.Worksheet, target));
            onWorkbookActivate = wb => Guard("workbook", () => OnWorkbook(wb));
            onWorkbookOpen = wb => Guard("workbook", () => OnWorkbook(wb));
            // The sheet cache: an edit drops the sheet's values (its version moves on), a recalculation only forgets them.
            onSheetChange = (sh, target) => Guard("sheet change", () => link?.OnSheetChanged(sh as Excel.Worksheet));
            onSheetCalculate = sh => Guard("sheet calculate", () => link?.OnSheetCalculated(sh as Excel.Worksheet));
            onWorkbookBeforeClose = (Excel.Workbook wb, ref bool cancel) => Guard("workbook close", () => link?.OnWorkbookClosing(wb));
            app.SheetSelectionChange += onSelectionChange;
            app.WorkbookActivate += onWorkbookActivate;
            app.WorkbookOpen += onWorkbookOpen;
            app.SheetChange += onSheetChange;
            app.SheetCalculate += onSheetCalculate;
            app.WorkbookBeforeClose += onWorkbookBeforeClose;
        }

        static void UnsubscribeExcel()
        {
            if (app == null) return;
            if (onSelectionChange != null) app.SheetSelectionChange -= onSelectionChange;
            if (onWorkbookActivate != null) app.WorkbookActivate -= onWorkbookActivate;
            if (onWorkbookOpen != null) app.WorkbookOpen -= onWorkbookOpen;
            if (onSheetChange != null) app.SheetChange -= onSheetChange;
            if (onSheetCalculate != null) app.SheetCalculate -= onSheetCalculate;
            if (onWorkbookBeforeClose != null) app.WorkbookBeforeClose -= onWorkbookBeforeClose;
            onSelectionChange = null;
            onWorkbookActivate = null;
            onWorkbookOpen = null;
            onSheetChange = null;
            onSheetCalculate = null;
            onWorkbookBeforeClose = null;
        }

        // WorkbookOpen / WorkbookActivate of a workbook with an "Ayarlar" sheet.  The window of a newly opened file becomes
        // the active one only after both events, so the work runs as a queued macro.  Only the key is taken here: the
        // workbook may be closed by the time the macro runs, so the macro works on the active workbook.
        static void OnWorkbook(Excel.Workbook wb)
        {
            if (wb == null || !ExcelLink.HasSettingsSheet(wb)) return;
            var key = WorkbookKey(wb);
            ExcelAsyncUtil.QueueAsMacro(() => Guard("auto-show", () => AutoShowWorkbook(key)));
        }

        // The automatic path never asks for an address and shows the pane once per workbook per session.  Later activations
        // only reload a pane that is visible in the active window, when the workbook's address differs; they never change
        // whether the pane is shown, so a user can keep it closed.
        static void AutoShowWorkbook(string key)
        {
            var wb = ActiveWorkbook();
            if (wb == null || !string.Equals(WorkbookKey(wb), key, StringComparison.OrdinalIgnoreCase))
                return;   // another workbook is active by now; this one's own WorkbookActivate comes when it is activated
            if (autoShown.Contains(key))
            {
                PaneHost.NavigateIfVisible(() => Settings.ResolveServerUrl(wb));
                return;
            }
            var url = Settings.ResolveServerUrl(wb);
            if (url == null)
            {
                Log.Write("auto-show skipped: no server url");
                return;
            }
            autoShown.Add(key);
            Log.Write("auto-show " + key);
            PaneHost.ShowAt(url);
        }

        internal static string WorkbookKey(Excel.Workbook wb) => string.IsNullOrEmpty(wb.Path) ? wb.Name : wb.FullName;

        static Excel.Workbook ActiveWorkbook()
        {
            try
            {
                return app?.ActiveWorkbook;
            }
            catch (Exception ex)
            {
                Log.Write("workbook error " + ex.Message);
                return null;
            }
        }

        // Every new pane gets its own ExcelLink; the previous pane's handlers are removed first.
        static void OnPaneCreated(ViewerPane pane)
        {
            Guard("pane events", () =>
            {
                UnbindPane();
                if (app == null) return;
                var current = new ExcelLink(app, pane);
                link = current;
                linkedPane = pane;
                onReady = (keys, features) => Guard("ready", () => OnReady(current, pane, keys));
                onPicked = json => Guard("picked", () =>
                    ExcelAsyncUtil.QueueAsMacro(() => Guard("picked", () => current.OnPicked(json))));
                onColorized = json => Guard("colorized", () => current.OnColorized(json));
                onAttributes = json => Guard("attributes", () =>
                    ExcelAsyncUtil.QueueAsMacro(() => Guard("attributes", () => current.OnAttributes(json))));
                onChecked = json => Guard("checked", () =>
                    ExcelAsyncUtil.QueueAsMacro(() => Guard("checked", () => current.OnChecked(json))));
                onCancelled = json => Guard("cancelled", () => Log.Write("page cancelled " + json));
                onUpdate = json => Guard("update", () => StartUpdate(pane, json));
                pane.Ready += onReady;
                pane.Picked += onPicked;
                pane.Colorized += onColorized;
                pane.Attributes += onAttributes;
                pane.Checked += onChecked;
                pane.Cancelled += onCancelled;
                pane.UpdateRequested += onUpdate;
                // Show() has started the navigation by the time this runs, so the pane knows its server address.
                ExcelAsyncUtil.QueueAsMacro(() => Guard("keys", () =>
                {
                    var pending = KeyAttributes.LoadFromServerAsync(pane.ServerUrl);   // never throws
                }));
            });
        }

        static void UnbindPane()
        {
            if (linkedPane != null)
            {
                linkedPane.Ready -= onReady;
                linkedPane.Picked -= onPicked;
                linkedPane.Colorized -= onColorized;
                linkedPane.Attributes -= onAttributes;
                linkedPane.Checked -= onChecked;
                linkedPane.Cancelled -= onCancelled;
                linkedPane.UpdateRequested -= onUpdate;
            }
            linkedPane = null;
            link = null;
            pending = null;
            onReady = null;
            onPicked = null;
            onColorized = null;
            onAttributes = null;
            onChecked = null;
            onCancelled = null;
            onUpdate = null;
        }

        // The page's "update { version }" (its Güncelle button): the package is downloaded from this pane's server address only
        // and staged; Updater reports to the page's update bar ("update-progress").  Installing waits until Excel has closed.
        static void StartUpdate(ViewerPane pane, string json)
        {
            var message = new JavaScriptSerializer().DeserializeObject(json) as Dictionary<string, object>;
            object value = null;
            if (message != null) message.TryGetValue("version", out value);
            var version = Convert.ToString(value, CultureInfo.InvariantCulture);
            Log.Write("update " + version + " requested from " + pane.ServerUrl);
            var running = Updater.StartAsync(pane.ServerUrl, version, (state, text) => pane.Post(new Dictionary<string, object>
            {
                { "type", "update-progress" },
                { "state", state },
                { "text", text },
            }));   // never throws
        }

        // The page is up: take its key list (or ask the server), then send the current selection and run the ribbon request
        // that waited for the page.  Excel is reached through a queued macro, because Excel may be busy (cell edit mode)
        // when the page's message arrives.
        static void OnReady(ExcelLink current, ViewerPane pane, string[] keys)
        {
            Action go = () =>
            {
                current.OnReady();
                RunPending(current, pane);
            };
            if (KeyAttributes.FromReady(keys))
            {
                ExcelAsyncUtil.QueueAsMacro(() => Guard("ready", go));
                return;
            }
            KeyAttributes.LoadFromServerAsync(pane.ServerUrl).ContinueWith(t =>
                ExcelAsyncUtil.QueueAsMacro(() => Guard("ready", go)));
        }

        // A "Model verisi" button: shows the pane when it is not shown in the active window, waits for the page's "ready"
        // once (a later press replaces a request still waiting), checks that the page offers `feature` (null: no check) and
        // runs `action` as a macro.
        internal static void RunOnPage(string feature, Action<ExcelLink> action)
        {
            var what = feature ?? "page";
            Guard(what, () =>
            {
                if (!PaneHost.IsVisibleHere) PaneHost.Show();
                var pane = PaneHost.Pane;
                var current = link;
                if (pane == null || current == null || !ReferenceEquals(linkedPane, pane))
                {
                    Log.Write(what + " skipped: no pane");   // e.g. the user cancelled the server address
                    return;
                }
                if (pane.IsPageReady)
                {
                    pending = null;
                    Run(feature, action, current, pane);
                    return;
                }
                pending = new PendingRun { Feature = feature, Action = action, Pane = pane };
                Log.Write(what + " waits for the page");
            });
        }

        static void RunPending(ExcelLink current, ViewerPane pane)
        {
            var p = pending;
            if (p == null || !ReferenceEquals(p.Pane, pane)) return;
            pending = null;
            Run(p.Feature, p.Action, current, pane);
        }

        static void Run(string feature, Action<ExcelLink> action, ExcelLink current, ViewerPane pane)
        {
            if (feature != null && !pane.Supports(feature))
            {
                pane.ShowStatus("Sunucu bu özelliği desteklemiyor: sunucuyu güncelleyin.");
                Log.Write(feature + " not supported by the page");
                return;
            }
            var what = feature ?? "page";
            ExcelAsyncUtil.QueueAsMacro(() => Guard(what, () => action(current)));
        }

        // Runs an event handler body; nothing may escape into Excel.
        static void Guard(string what, Action action)
        {
            try
            {
                action();
            }
            catch (Exception ex)
            {
                Log.Write(what + " error " + ex.Message + " [" + ex.GetType().FullName + "]");
            }
        }

        // Loads x86\ or x64\WebView2Loader.dll from the XLL folder before any WebView2 use, so the managed
        // WebView2 assembly binds to this copy.
        static void PinWebView2Loader()
        {
            try
            {
                var xllDir = Path.GetDirectoryName(ExcelDnaUtil.XllPath);
                var path = Path.Combine(xllDir, IntPtr.Size == 8 ? "x64" : "x86", "WebView2Loader.dll");
                var handle = Native.LoadLibrary(path);
                if (handle == IntPtr.Zero)
                    Log.Write("loader failed " + path + " error " + Marshal.GetLastWin32Error());
                else
                    Log.Write("loader loaded " + path);
            }
            catch (Exception ex)
            {
                Log.Write("loader failed " + ex.Message);
            }
        }

        // The one viewer task pane.  Excel binds a task pane to the window that was active when it was created, so the
        // pane is recreated in the active window when it is shown there, or when its own window has been closed (stale).
        internal static class PaneHost
        {
            static CustomTaskPane taskPane;
            static bool showing;   // Show() is running (its dialog or a pane creation can raise Excel events that call it again)

            public static ViewerPane Pane { get; private set; }

            // Raised after a new ViewerPane was created (first show, or a recreation in another window).
            public static event Action<ViewerPane> PaneCreated;

            // Hides the pane when it is visible in the active window; otherwise shows it there.
            public static void Toggle()
            {
                try
                {
                    if (taskPane != null && IsOnActiveWindow() && taskPane.Visible)
                    {
                        taskPane.Visible = false;
                        return;
                    }
                }
                catch (Exception ex)
                {
                    Stale(ex);
                }
                Show();
            }

            // Opens the pane in the active window and loads the page from the active workbook's Ayarlar!Sunucu, else the saved
            // address, else the address the user enters now.  A different address than the page's reloads it.
            public static void Show() => Show(null);

            // Opens the pane in the active window at `url`; never asks the user.
            public static void ShowAt(string url) => Show(url);

            // True when the pane exists and is shown in the active window.
            public static bool IsVisibleHere
            {
                get
                {
                    try
                    {
                        return taskPane != null && taskPane.Visible && IsOnActiveWindow();
                    }
                    catch (Exception ex)
                    {
                        Stale(ex);
                        return false;
                    }
                }
            }

            // True when the pane exists and is shown (in whichever window it belongs to).
            public static bool IsVisible
            {
                get
                {
                    try
                    {
                        return taskPane != null && taskPane.Visible;
                    }
                    catch (Exception ex)
                    {
                        Stale(ex);
                        return false;
                    }
                }
            }

            // When the pane is visible in the active window, reloads the page if `resolveUrl` gives another address; otherwise
            // leaves the pane as it is (the address is not even looked up).
            public static void NavigateIfVisible(Func<string> resolveUrl)
            {
                try
                {
                    if (taskPane == null || !taskPane.Visible || !IsOnActiveWindow()) return;
                    var url = resolveUrl();
                    if (url != null) NavigateIfChanged(url);
                }
                catch (Exception ex)
                {
                    Stale(ex);
                }
            }

            static void Show(string url)
            {
                if (showing)
                {
                    Log.Write("pane show re-entered, ignored");
                    return;
                }
                showing = true;
                try
                {
                    if (url == null) url = Settings.ResolveServerUrl(ActiveWorkbook());
                    if (url == null)
                    {
                        url = ServerUrlForm.Ask(Settings.ServerUrl);
                        if (url == null) return;
                        Settings.ServerUrl = url;
                        Log.Write("server url set " + url);
                    }
                    try
                    {
                        ShowInActiveWindow(url);
                    }
                    catch (Exception ex)
                    {
                        Stale(ex);
                        ShowInActiveWindow(url);   // one retry with a fresh pane; a second failure is reported below
                    }
                }
                catch (Exception ex)
                {
                    Report(ex);
                }
                finally
                {
                    showing = false;
                }
            }

            // Reloads the page from a new server address when the pane exists.
            public static void ServerUrlChanged(string url)
            {
                if (Pane != null) NavigateIfChanged(url);
            }

            public static void Close()
            {
                Drop();
            }

            static void ShowInActiveWindow(string url)
            {
                if (taskPane != null && !IsOnActiveWindow())
                {
                    Log.Write("pane follows the active window");
                    Drop();
                }
                EnsureCreated();
                taskPane.Visible = true;
                NavigateIfChanged(url);
            }

            // True when the pane belongs to Excel's active window, or when there is no workbook window to follow.
            // Throws when the pane's window is gone (the COM objects behind a stale pane fail on access).
            static bool IsOnActiveWindow()
            {
                var active = ActiveWindowHwnd();
                if (active == null) return true;
                var paneWindow = taskPane.Window;
                return paneWindow != null && Hwnd(paneWindow) == active.Value;
            }

            static int? ActiveWindowHwnd()
            {
                var app = ExcelDnaUtil.Application;
                var window = app.GetType().InvokeMember("ActiveWindow", BindingFlags.GetProperty, null, app, null);
                return window == null ? (int?)null : Hwnd(window);
            }

            static int Hwnd(object window) =>
                Convert.ToInt32(window.GetType().InvokeMember("Hwnd", BindingFlags.GetProperty, null, window, null));

            static void EnsureCreated()
            {
                if (taskPane != null) return;
                var created = CustomTaskPaneFactory.CreateCustomTaskPane(typeof(ViewerPane), "Model Görüntüleyici");
                created.DockPosition = MsoCTPDockPosition.msoCTPDockPositionRight;
                created.Width = 420;
                Pane = (ViewerPane)created.ContentControl;
                taskPane = created;
                var active = ActiveWindowHwnd();
                Log.Write("pane created (window " + (active.HasValue ? active.Value.ToString() : "none") + ")");
                PaneCreated?.Invoke(Pane);
            }

            static void NavigateIfChanged(string url)
            {
                if (Pane.ServerUrl == url) return;
                var pending = Pane.NavigateAsync(url);   // never throws; failures are shown in the pane
            }

            static void Stale(Exception ex)
            {
                Log.Write("pane stale " + ex.Message + " [" + ex.GetType().FullName + "]");
                Drop();
            }

            // Forgets the current pane and releases what can still be released.
            static void Drop()
            {
                var oldPane = taskPane;
                var oldControl = Pane;
                taskPane = null;
                Pane = null;
                try
                {
                    oldPane?.Delete();
                }
                catch (Exception ex)
                {
                    Log.Write("pane delete failed " + ex.Message);
                }
                try
                {
                    oldControl?.Dispose();
                }
                catch (Exception ex)
                {
                    Log.Write("pane dispose failed " + ex.Message);
                }
            }

            static void Report(Exception ex)
            {
                Log.Write("pane error " + ex.Message + " [" + ex.GetType().FullName + "]");
                MessageBox.Show("Görev bölmesi açılamadı: " + ex.Message, "Model Görüntüleyici",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}
