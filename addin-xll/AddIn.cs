// Excel-DNA entry point: Excel calls AutoOpen when the XLL loads and AutoClose when it is removed.
// Owns the add-in lifecycle and the single viewer task pane (PaneHost).
using System;
using System.IO;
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

        // The one viewer task pane; created on first show and kept until the add-in closes.
        internal static class PaneHost
        {
            static CustomTaskPane taskPane;

            public static ViewerPane Pane { get; private set; }

            // Shows the pane, or hides it when it is already visible.
            public static void Toggle()
            {
                try
                {
                    if (taskPane != null && taskPane.Visible) taskPane.Visible = false;
                    else Show();
                }
                catch (Exception ex)
                {
                    Report(ex);
                }
            }

            // Opens the pane (asking for the server address when none is saved) and loads the viewer page.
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
                    EnsureCreated();
                    taskPane.Visible = true;
                    NavigateIfChanged(url);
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
                try
                {
                    taskPane?.Delete();
                    Pane?.Dispose();
                }
                catch (Exception ex)
                {
                    Log.Write("pane error " + ex.Message);
                }
                taskPane = null;
                Pane = null;
            }

            static void EnsureCreated()
            {
                if (taskPane != null) return;
                var created = CustomTaskPaneFactory.CreateCustomTaskPane(typeof(ViewerPane), "Model Görüntüleyici");
                created.DockPosition = MsoCTPDockPosition.msoCTPDockPositionRight;
                created.Width = 420;
                Pane = (ViewerPane)created.ContentControl;
                taskPane = created;
                Log.Write("pane created");
            }

            static void NavigateIfChanged(string url)
            {
                if (Pane.ServerUrl == url) return;
                var pending = Pane.NavigateAsync(url);   // never throws; failures are shown in the pane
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
