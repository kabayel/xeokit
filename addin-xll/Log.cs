// Add-in log: %LOCALAPPDATA%\K-Tech_addons\log.txt, one time-stamped line per call.  Never throws.
using System;
using System.Globalization;
using System.IO;

namespace KTechAddons
{
    public static class Log
    {
        const long MaxBytes = 1024 * 1024;   // the file starts over once it is larger than this
        static readonly object Gate = new object();

        public static string FilePath =>
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "K-Tech_addons", "log.txt");

        public static void Write(string line)
        {
            try
            {
                lock (Gate)
                {
                    var path = FilePath;
                    Directory.CreateDirectory(Path.GetDirectoryName(path));
                    var info = new FileInfo(path);
                    if (info.Exists && info.Length > MaxBytes) File.Delete(path);
                    File.AppendAllText(path,
                        DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss ", CultureInfo.InvariantCulture) + line + Environment.NewLine);
                }
            }
            catch
            {
                // logging must never break the add-in
            }
        }
    }
}
