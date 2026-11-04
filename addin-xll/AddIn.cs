// Excel-DNA entry point: Excel calls AutoOpen when the XLL loads and AutoClose when it is removed.
// Owns the add-in lifecycle and the single viewer task pane (PaneHost).
using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;

namespace XktAddin
{
    public class AddIn : IExcelAddIn
    {
        public void AutoOpen()
        {
            Log.Write("AutoOpen");
            PinWebView2Loader();
            // The pane needs an Excel window, so it is created once Excel is ready for macros.
            if (Settings.AutoShow) ExcelAsyncUtil.QueueAsMacro(PaneHost.Show);
        }

        public void AutoClose()
        {
            Log.Write("AutoClose");
            PaneHost.Close();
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

            // Opens the pane in the active window (asking for the server address when none is saved) and loads the page.
            public static void Show()
            {
                try
                {
                    var url = Settings.ServerUrl;
                    if (!Settings.IsValidServerUrl(url))
                    {
                        url = ServerUrlForm.Ask(url);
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
