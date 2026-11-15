// One-click update (the viewer's "Güncelle", E6): downloads the package the server offers, checks it, stages it in
// %LOCALAPPDATA%\K-Tech_addons-update\<version>\ and starts the staged guncelle.ps1, which installs it only after Excel has
// closed and the user said yes.  Nothing is installed or run from here.
using System;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;

namespace KTechAddons
{
    internal static class Updater
    {
        const string MutexName = @"Local\K-Tech_addons-update";   // held by a waiting guncelle.ps1
        const long MaxUnpackedBytes = 200L * 1024 * 1024;          // a sane ceiling for the package (today about 1 MB)
        const long MaxZipBytes = 100L * 1024 * 1024;               // the download itself
        const long MaxTextBytes = 64 * 1024;                       // version.txt
        const string ReadyText = "Güncelleme hazır: Excel'i kapattığınızda kurulum sorulacak.";
        const string DownloadingText = "İndiriliyor...";
        const string TimedOutText = "Güncelleme indirilemedi: süre doldu.";

        // No redirects: the files come from the pane's server address and nowhere else.  The time limit of a whole update
        // is a CancellationToken (UpdateTimeout): HttpClient.Timeout alone ends at the headers with ResponseHeadersRead.
        static readonly HttpClient http = new HttpClient(new HttpClientHandler { AllowAutoRedirect = false })
        {
            Timeout = System.Threading.Timeout.InfiniteTimeSpan,
        };
        static int busy;   // 1 while an update is being downloaded

        sealed class UpdateFailed : Exception
        {
            public UpdateFailed(string message) : base(message) { }
        }

        // 10 minutes for the downloads (version.txt and the zip) together; the extraction afterwards is not timed.
        // XKT_UPDATE_TIMEOUT_MS (tests) sets another limit.
        static TimeSpan UpdateTimeout
        {
            get
            {
                long ms;
                return long.TryParse(Environment.GetEnvironmentVariable("XKT_UPDATE_TIMEOUT_MS"), out ms) && ms > 0
                    ? TimeSpan.FromMilliseconds(ms) : TimeSpan.FromMinutes(10);
            }
        }

        public static string StageRoot =>
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "K-Tech_addons-update");

        // Downloads and stages `version` from `serverUrl` and starts the helper; `progress(state, text)` gets "downloading",
        // then "ready" or "failed" with the text for the update bar.  Never throws.  A second call while one runs is ignored.
        public static Task StartAsync(string serverUrl, string version, Action<string, string> progress)
        {
            if (Interlocked.CompareExchange(ref busy, 1, 0) != 0)
            {
                Log.Write("update already running, request ignored");
                Report(progress, "downloading", DownloadingText);   // the bar keeps showing the download under way
                return Task.FromResult(0);
            }
            return Task.Run(async () =>
            {
                try
                {
                    using (var cts = new CancellationTokenSource(UpdateTimeout))
                        await RunAsync(serverUrl, version, progress, cts.Token).ConfigureAwait(false);
                }
                catch (UpdateFailed ex)
                {
                    Log.Write("update failed: " + ex.Message);
                    Report(progress, "failed", ex.Message);
                }
                catch (Exception ex)
                {
                    Log.Write("update error " + ex.Message + " [" + ex.GetType().FullName + "]");
                    Report(progress, "failed", "Güncelleme yapılamadı: " + ex.Message);
                }
                finally
                {
                    Interlocked.Exchange(ref busy, 0);
                }
            });
        }

        static async Task RunAsync(string serverUrl, string version, Action<string, string> progress, CancellationToken token)
        {
            if (version == null || !Regex.IsMatch(version, @"^\d+(\.\d+){1,3}$"))
                throw new UpdateFailed("Güncelleme sürümü geçersiz: " + version);
            if (!IsUsableServer(serverUrl))
                throw new UpdateFailed("Güncelleme indirilemedi: sunucu adresi geçersiz.");
            if (HelperWaiting())
            {
                Log.Write("update: a helper is already waiting");
                Report(progress, "ready", ReadyText);
                return;
            }
            Report(progress, "downloading", DownloadingText);
            var baseUrl = serverUrl.TrimEnd('/') + "/addin/";

            // version.txt: the announced version, and newer than this add-in
            var remote = (await GetTextAsync(baseUrl + "version.txt", token).ConfigureAwait(false)).Trim().TrimStart('\uFEFF').Trim();
            if (remote != version)
                throw new UpdateFailed("Sunucudaki sürüm (" + remote + ") duyurulan sürümle (" + version + ") aynı değil.");
            if (!DataPlan.IsNewerVersion(remote, AddIn.Version))
                throw new UpdateFailed("Sunucudaki sürüm (" + remote + ") kurulu sürümden (" + AddIn.Version + ") yeni değil.");

            var root = StageRoot;
            Directory.CreateDirectory(root);
            CleanStages(root);   // no helper waits (checked above), so every staged folder is left over
            var stage = Path.Combine(root, version);
            var zipPath = Path.Combine(root, version + ".zip");
            try
            {
                await DownloadAsync(baseUrl + "K-Tech_addons.zip", zipPath, token).ConfigureAwait(false);
                Extract(zipPath, stage);
            }
            finally
            {
                TryDelete(zipPath);
            }
            StartHelper(stage, serverUrl, version);
            Report(progress, "ready", ReadyText);
        }

        // http(s), absolute, and nothing the command lines of the helper and kur.bat would read differently.
        static bool IsUsableServer(string url)
        {
            Uri uri;
            return !string.IsNullOrEmpty(url) && Uri.TryCreate(url, UriKind.Absolute, out uri)
                && (uri.Scheme == Uri.UriSchemeHttp || uri.Scheme == Uri.UriSchemeHttps)
                && Regex.IsMatch(url, "^https?://[^\\s\"%]+$", RegexOptions.IgnoreCase);
        }

        // True when a guncelle.ps1 holds the mutex (it waits for Excel to close or asks the user).
        static bool HelperWaiting()
        {
            using (var mutex = new Mutex(false, MutexName))
            {
                bool owned;
                try
                {
                    owned = mutex.WaitOne(0);
                }
                catch (AbandonedMutexException)
                {
                    owned = true;   // its holder ended without releasing it
                }
                if (owned) mutex.ReleaseMutex();
                return !owned;
            }
        }

        static async Task<string> GetTextAsync(string url, CancellationToken token)
        {
            using (var response = await SendAsync(url, token).ConfigureAwait(false))
            using (var buffer = new MemoryStream())
            {
                await CopyLimitedAsync(response, buffer, MaxTextBytes, token).ConfigureAwait(false);
                return new UTF8Encoding(false).GetString(buffer.ToArray());
            }
        }

        static async Task DownloadAsync(string url, string path, CancellationToken token)
        {
            using (var response = await SendAsync(url, token).ConfigureAwait(false))
            using (var file = new FileStream(path, FileMode.Create, FileAccess.Write, FileShare.None))
            {
                var bytes = await CopyLimitedAsync(response, file, MaxZipBytes, token).ConfigureAwait(false);
                Log.Write("update downloaded " + url + " (" + bytes + " bytes)");
            }
        }

        // GET without caches; any answer but 2xx (a redirect, 401 behind HTTP Basic, 404) fails with its status code.
        static async Task<HttpResponseMessage> SendAsync(string url, CancellationToken token)
        {
            var request = new HttpRequestMessage(HttpMethod.Get, url);
            request.Headers.CacheControl = new CacheControlHeaderValue { NoCache = true };
            HttpResponseMessage response;
            try
            {
                response = await http.SendAsync(request, HttpCompletionOption.ResponseHeadersRead, token).ConfigureAwait(false);
            }
            catch (OperationCanceledException)
            {
                throw new UpdateFailed(TimedOutText);
            }
            catch (HttpRequestException ex)
            {
                throw new UpdateFailed("Güncelleme indirilemedi: " + (ex.InnerException ?? ex).Message);
            }
            if (!response.IsSuccessStatusCode)
            {
                var code = (int)response.StatusCode;
                response.Dispose();
                Log.Write("update GET " + url + " -> " + code);
                throw new UpdateFailed("Güncelleme indirilemedi (" + code + ")");
            }
            return response;
        }

        // Copies the response body to `target`, at most `max` bytes (a larger Content-Length fails before the copy), until
        // `token` ends.  .NET Framework's response stream does not stop a pending read for a token, so a cancellation also
        // disposes the response, which aborts the connection and ends the read.  Returns the number of bytes copied.
        static async Task<long> CopyLimitedAsync(HttpResponseMessage response, Stream target, long max, CancellationToken token)
        {
            var tooBig = "Güncelleme indirilemedi: dosya çok büyük (en çok " + max / (1024 * 1024) + " MB).";
            if (max < 1024 * 1024) tooBig = "Güncelleme indirilemedi: dosya çok büyük.";
            var declared = response.Content.Headers.ContentLength;
            if (declared > max) throw new UpdateFailed(tooBig);
            long total = 0;
            try
            {
                // runs on the token's timer thread: an exception there would end Excel (.NET Framework), so none leaves it
                using (token.Register(() =>
                {
                    try { response.Dispose(); }
                    catch (Exception ex) { Log.Write("update cancel " + ex.Message); }
                }))
                using (var body = await response.Content.ReadAsStreamAsync().ConfigureAwait(false))
                {
                    var buffer = new byte[81920];
                    while (true)
                    {
                        token.ThrowIfCancellationRequested();
                        var n = await body.ReadAsync(buffer, 0, buffer.Length, token).ConfigureAwait(false);
                        if (n == 0) break;
                        total += n;
                        if (total > max) throw new UpdateFailed(tooBig);
                        await target.WriteAsync(buffer, 0, n, token).ConfigureAwait(false);
                    }
                }
            }
            catch (UpdateFailed)
            {
                throw;
            }
            catch (Exception) when (token.IsCancellationRequested)
            {
                throw new UpdateFailed(TimedOutText);
            }
            catch (Exception ex) when (ex is IOException || ex is HttpRequestException || ex is ObjectDisposedException
                || ex is System.Net.WebException)
            {
                throw new UpdateFailed("Güncelleme indirilemedi: " + (ex.InnerException ?? ex).Message);
            }
            return total;
        }

        // Checks the entry list (expected files, no unsafe names), then extracts every entry into a fresh `stage`, each one
        // only where its full path stays inside the stage.
        static void Extract(string zipPath, string stage)
        {
            using (var zip = ZipFile.OpenRead(zipPath))
            {
                var problems = DataPlan.PackageProblems(zip.Entries.Select(e => e.FullName));
                if (problems.Count > 0)
                {
                    Log.Write("update package rejected: " + string.Join("; ", problems));
                    throw new UpdateFailed("Güncelleme paketi geçersiz: " + string.Join("; ", problems.Take(3)));
                }
                if (zip.Entries.Sum(e => e.Length) > MaxUnpackedBytes)
                    throw new UpdateFailed("Güncelleme paketi geçersiz: çok büyük.");
                var targets = zip.Entries.Select(e => new { Entry = e, Path = DataPlan.StageEntryPath(stage, e.FullName) }).ToList();
                var unsafeEntry = targets.FirstOrDefault(t => t.Path == null);
                if (unsafeEntry != null)
                    throw new UpdateFailed("Güncelleme paketi geçersiz: güvenli olmayan dosya yolu " + unsafeEntry.Entry.FullName);

                if (Directory.Exists(stage)) Directory.Delete(stage, true);
                Directory.CreateDirectory(stage);
                foreach (var t in targets)
                {
                    if (t.Path.EndsWith("\\", StringComparison.Ordinal))
                    {
                        Directory.CreateDirectory(t.Path);
                        continue;
                    }
                    Directory.CreateDirectory(Path.GetDirectoryName(t.Path));
                    t.Entry.ExtractToFile(t.Path, true);
                }
                Log.Write("update staged " + targets.Count + " entries in " + stage);
            }
        }

        // The helper is a separate process: it outlives Excel, waits for it to close and asks before running kur.bat.
        static void StartHelper(string stage, string serverUrl, string version)
        {
            var script = Path.Combine(stage, "guncelle.ps1");
            var psi = new ProcessStartInfo
            {
                FileName = Path.Combine(Environment.SystemDirectory, @"WindowsPowerShell\v1.0\powershell.exe"),
                Arguments = "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File \"" + script + "\" -Stage \"" + stage
                    + "\" -Server \"" + serverUrl + "\" -Version \"" + version + "\"",
                UseShellExecute = false,
                CreateNoWindow = true,
                WorkingDirectory = Path.GetDirectoryName(stage),
            };
            try
            {
                using (var process = Process.Start(psi))
                    Log.Write("update helper started (pid " + process.Id + ") for " + version);
            }
            catch (Exception ex)
            {
                Log.Write("update helper failed to start: " + ex.Message);
                throw new UpdateFailed("Güncelleme başlatılamadı: " + ex.Message);
            }
        }

        // Removes staged folders and partial downloads left by earlier attempts; the helper's log stays.
        static void CleanStages(string root)
        {
            foreach (var dir in Directory.GetDirectories(root))
            {
                try
                {
                    Directory.Delete(dir, true);
                }
                catch (Exception ex)
                {
                    Log.Write("update: could not remove " + dir + ": " + ex.Message);
                }
            }
            foreach (var zip in Directory.GetFiles(root, "*.zip")) TryDelete(zip);
        }

        static void TryDelete(string path)
        {
            try
            {
                if (File.Exists(path)) File.Delete(path);
            }
            catch (Exception ex)
            {
                Log.Write("update: could not delete " + path + ": " + ex.Message);
            }
        }

        static void Report(Action<string, string> progress, string state, string text)
        {
            try
            {
                progress?.Invoke(state, text);
            }
            catch (Exception ex)
            {
                Log.Write("update progress error " + ex.Message);
            }
        }
    }
}
