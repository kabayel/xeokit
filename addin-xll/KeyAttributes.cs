// The key attribute list the add-in matches sheet headers against.  It comes from the viewer page's "ready" message; when
// the page sends none, from GET <server>/api/settings; otherwise Bridge.DefaultKeyAttributes stays in use.
using System;
using System.Collections.Generic;
using System.Linq;
using System.Net.Http;
using System.Threading.Tasks;
using System.Web.Script.Serialization;

namespace KTechAddons
{
    internal static class KeyAttributes
    {
        static readonly HttpClient http = new HttpClient { Timeout = TimeSpan.FromSeconds(5) };
        static volatile string[] current = Bridge.DefaultKeyAttributes;
        static volatile bool fromReady;   // the list came from the page: a later api/settings answer must not replace it

        public static IList<string> Current => current;

        // Takes the list of a "ready" message.  False when the message had none (null or empty): the caller then asks the server.
        public static bool FromReady(string[] keys)
        {
            var list = Clean(keys);
            if (list == null)
            {
                fromReady = false;
                return false;
            }
            current = list;
            fromReady = true;
            Log.Write("keyAttributes from ready (" + list.Length + ")");
            return true;
        }

        // GET <serverUrl>/api/settings (5 s) and take its keyAttributes.  Never throws; a 401 or any error keeps the current list.
        public static async Task LoadFromServerAsync(string serverUrl)
        {
            if (fromReady || string.IsNullOrEmpty(serverUrl)) return;
            try
            {
                using (var response = await http.GetAsync(serverUrl.TrimEnd('/') + "/api/settings").ConfigureAwait(false))
                {
                    if (!response.IsSuccessStatusCode)
                    {
                        Log.Write("keyAttributes api/settings " + (int)response.StatusCode + ", keeping " + current.Length);
                        return;
                    }
                    var text = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                    var body = new JavaScriptSerializer().DeserializeObject(text) as Dictionary<string, object>;
                    object value;
                    var list = body != null && body.TryGetValue("keyAttributes", out value) ? Clean(value as object[]) : null;
                    if (list == null)
                    {
                        Log.Write("keyAttributes api/settings has no list, keeping " + current.Length);
                        return;
                    }
                    if (fromReady) return;   // a "ready" message arrived meanwhile and wins
                    current = list;
                    Log.Write("keyAttributes from api/settings (" + list.Length + ")");
                }
            }
            catch (Exception ex)
            {
                Log.Write("keyAttributes api/settings failed: " + ex.Message + ", keeping " + current.Length);
            }
        }

        // Non-empty names as text; null when nothing is left.
        static string[] Clean(IEnumerable<object> items)
        {
            if (items == null) return null;
            var list = items.Select(s => Convert.ToString(s)).Where(s => !string.IsNullOrWhiteSpace(s)).ToArray();
            return list.Length == 0 ? null : list;
        }
    }
}
