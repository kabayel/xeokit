// Per-user add-in settings in HKCU\Software\Xkt\ExcelAddin: ServerUrl (string) and AutoShow ("1" opens the pane on load).
using System;
using Microsoft.Win32;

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
