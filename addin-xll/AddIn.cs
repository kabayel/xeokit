// Excel-DNA entry point: Excel calls AutoOpen when the XLL loads and AutoClose when it is removed.
// Owns the add-in lifecycle and the single viewer task pane (PaneHost), and wires Excel's events and the pane's events to
// ExcelLink, which does the work.
using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using Excel = Microsoft.Office.Interop.Excel;

namespace XktAddin
{
    public class AddIn : IExcelAddIn
    {
        // Kept in fields so the COM event sinks stay alive and can be removed in AutoClose.
        static Excel.Application app;
        static Excel.AppEvents_SheetSelectionChangeEventHandler onSelectionChange;
        static Excel.AppEvents_WorkbookActivateEventHandler onWorkbookActivate;
        static Excel.AppEvents_WorkbookOpenEventHandler onWorkbookOpen;
        static ExcelLink link;              // bound to the current pane
        static ViewerPane linkedPane;
        static Action<string[]> onReady;
        static Action<string> onPicked;
        static bool showQueued;

        public void AutoOpen()
        {
            Log.Write("AutoOpen");
            PinWebView2Loader();
            Guard("events", SubscribeExcel);
            PaneHost.PaneCreated += OnPaneCreated;
            // The pane needs an Excel window, so it is created once Excel is ready for macros.  A workbook opened together
            // with Excel may already be open here (its WorkbookOpen came before the subscription), so look at it as well.
            ExcelAsyncUtil.QueueAsMacro(() => Guard("startup", () =>
            {
                if (Settings.AutoShow || ActiveWorkbookHasSettings()) PaneHost.Show();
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
            app.SheetSelectionChange += onSelectionChange;
            app.WorkbookActivate += onWorkbookActivate;
            app.WorkbookOpen += onWorkbookOpen;
        }

        static void UnsubscribeExcel()
        {
            if (app == null) return;
            if (onSelectionChange != null) app.SheetSelectionChange -= onSelectionChange;
            if (onWorkbookActivate != null) app.WorkbookActivate -= onWorkbookActivate;
            if (onWorkbookOpen != null) app.WorkbookOpen -= onWorkbookOpen;
            onSelectionChange = null;
            onWorkbookActivate = null;
            onWorkbookOpen = null;
        }

        // A workbook with an "Ayarlar" sheet opens the pane by itself (at its address).  Open and Activate both arrive for a
        // newly opened file, and its window becomes the active one only after them, so the show is queued once.
        static void OnWorkbook(Excel.Workbook wb)
        {
            if (wb == null || showQueued || !ExcelLink.HasSettingsSheet(wb)) return;
            showQueued = true;
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                showQueued = false;
                PaneHost.Show();
            });
        }

        static bool ActiveWorkbookHasSettings()
        {
            var wb = ActiveWorkbook();
            return wb != null && ExcelLink.HasSettingsSheet(wb);
        }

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
                onReady = keys => Guard("ready", () => OnReady(current, pane, keys));
                onPicked = json => Guard("picked", () =>
                    ExcelAsyncUtil.QueueAsMacro(() => Guard("picked", () => current.OnPicked(json))));
                pane.Ready += onReady;
                pane.Picked += onPicked;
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
            }
            linkedPane = null;
            link = null;
            onReady = null;
            onPicked = null;
        }

        // The page is up: take its key list (or ask the server), then send the current selection.  Excel is reached
        // through a queued macro, because Excel may be busy (cell edit mode) when the page's message arrives.
        static void OnReady(ExcelLink current, ViewerPane pane, string[] keys)
        {
            if (KeyAttributes.FromReady(keys))
            {
                ExcelAsyncUtil.QueueAsMacro(() => Guard("ready", current.OnReady));
                return;
            }
            KeyAttributes.LoadFromServerAsync(pane.ServerUrl).ContinueWith(t =>
                ExcelAsyncUtil.QueueAsMacro(() => Guard("ready", current.OnReady)));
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
            public static void Show()
            {
                try
                {
                    var url = Settings.ResolveServerUrl(ActiveWorkbook());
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
