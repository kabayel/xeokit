// Per-user add-in settings in HKCU\Software\Xkt\ExcelAddin: ServerUrl (string) and AutoShow ("1" opens the pane on load).
// The server address of a workbook with an "Ayarlar" sheet comes from that sheet first (ResolveServerUrl).
using System;
using Microsoft.Win32;
using Excel = Microsoft.Office.Interop.Excel;

namespace XktAddin
{
    internal static class Settings
    {
        const string KeyPath = @"Software\Xkt\ExcelAddin";

        // The saved server address, trimmed; null when it is missing or empty.
        public static string ServerUrl
        {
            get
            {
                var text = Read("ServerUrl")?.Trim();
                return string.IsNullOrEmpty(text) ? null : text;
            }
            set
            {
                using (var key = Registry.CurrentUser.CreateSubKey(KeyPath))
                {
                    key.SetValue("ServerUrl", value ?? "", RegistryValueKind.String);
                }
            }
        }

        // True when AutoShow is 1 (REG_SZ "1" or REG_DWORD 1).
        public static bool AutoShow => Read("AutoShow")?.Trim() == "1";

        // The server address for a workbook: Ayarlar!Sunucu when it is a valid address, else the registry value when valid,
        // else null (the caller asks the user).
        public static string ResolveServerUrl(Excel.Workbook workbook)
        {
            string fromSheet = null;
            try
            {
                var rows = workbook == null ? null : ExcelLink.SettingsRows(workbook);
                fromSheet = rows == null ? null : Bridge.ReadServerSetting(rows);
            }
            catch (Exception ex)
            {
                Log.Write("settings error " + ex.Message);
            }
            if (IsValidServerUrl(fromSheet))
            {
                Log.Write("server url from Ayarlar " + fromSheet);
                return fromSheet;
            }
            if (fromSheet != null) Log.Write("server url in Ayarlar is not valid: " + fromSheet);
            var saved = ServerUrl;
            if (IsValidServerUrl(saved))
            {
                Log.Write("server url from registry " + saved);
                return saved;
            }
            Log.Write("server url none");
            return null;
        }

        // https:// to any host, or plain http:// only to this machine (localhost / 127.0.0.1).
        public static bool IsValidServerUrl(string url)
        {
            Uri uri;
            if (string.IsNullOrWhiteSpace(url) || !Uri.TryCreate(url.Trim(), UriKind.Absolute, out uri)) return false;
            if (string.IsNullOrEmpty(uri.Host)) return false;
            if (uri.Scheme == Uri.UriSchemeHttps) return true;
            return uri.Scheme == Uri.UriSchemeHttp && (uri.Host == "localhost" || uri.Host == "127.0.0.1");
        }

        static string Read(string name)
        {
            try
            {
                using (var key = Registry.CurrentUser.OpenSubKey(KeyPath))
                {
                    return key?.GetValue(name)?.ToString();
                }
            }
            catch (Exception ex)
            {
                Log.Write("settings error " + ex.Message);
                return null;
            }
        }
    }
}
