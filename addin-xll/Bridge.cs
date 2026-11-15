// Pure logic of the Excel add-in, the C# counterpart of viewer/addin/addin-logic.mjs: no Excel, no WebView2, so the tests run it alone.
// Keep the semantics identical to the JavaScript version.
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace KTechAddons
{
    public static class Bridge
    {
        // Key attributes used when the server does not send its own list (same list as server.mjs, index.html and taskpane.js).
        public static readonly string[] DefaultKeyAttributes =
        {
            "Pipeline Reference", "Unique Spool", "SpoolNumber", "ISOKEY-Unique", "ISOKEY-SPL", "TestPackage", "UniqueNumbers",
            "Test Company", "Montage Company", "CWA",
        };

        // Rows of the sheet to read for a selection (1-based Excel row numbers).
        public struct Window
        {
            public int Row;        // first sheet row
            public int Count;      // number of rows, at most the limit
            public bool Capped;    // more rows were selected than the limit
        }

        // Cell value -> text, as JavaScript's String(v) gives it for the values the sheet holds: null/empty -> "", numbers in
        // round-trip form with an invariant decimal point (12345.0 -> "12345").
        internal static string Text(object v)
        {
            if (v == null) return "";
            var s = v as string;
            if (s != null) return s;
            if (v is bool) return (bool)v ? "true" : "false";
            if (v is double || v is float || v is decimal || v is int || v is long || v is short || v is byte
                || v is sbyte || v is uint || v is ulong || v is ushort)
                return Convert.ToDouble(v, CultureInfo.InvariantCulture).ToString("R", CultureInfo.InvariantCulture);
            return Convert.ToString(v, CultureInfo.InvariantCulture) ?? "";
        }

        // Same comparison the viewer and the server use: letters and digits only, upper case.
        public static string Canon(object s) => Regex.Replace(Text(s).ToUpperInvariant(), @"[^\p{L}\p{N}]", "");

        internal struct KeyColumn
        {
            public int Index;
            public string Key;
        }

        // Header column index -> key attribute (first column wins when two headers have the same canon form).
        internal static List<KeyColumn> KeyColumns(object[] header, IList<string> keyAttributes)
        {
            var byCanon = new Dictionary<string, string>();
            foreach (var k in keyAttributes ?? new string[0])
            {
                var c = Canon(k);
                if (!byCanon.ContainsKey(c)) byCanon[c] = k;
            }
            var seen = new HashSet<string>();
            var cols = new List<KeyColumn>();
            var h = header ?? new object[0];
            for (int i = 0; i < h.Length; i++)
            {
                var c = Canon(h[i]);
                string key;
                if (!byCanon.TryGetValue(c, out key) || seen.Contains(c)) continue;
                seen.Add(c);
                cols.Add(new KeyColumn { Index = i, Key = key });
            }
            return cols;
        }

        // True when at least one header cell names a key attribute (canon comparison).
        public static bool HasKeyColumn(object[] header, IList<string> keyAttributes) => KeyColumns(header, keyAttributes).Count > 0;

        // Selected sheet rows -> [{ key: value }] for the viewer.
        public static List<Dictionary<string, string>> RowsFromRange(object[] header, object[][] rows, IList<string> keyAttributes)
        {
            var output = new List<Dictionary<string, string>>();
            var cols = KeyColumns(header, keyAttributes);
            if (cols.Count == 0 || rows == null) return output;
            var headerText = header.Select(Text).ToArray();
            foreach (var r in rows)
            {
                var row = r ?? new object[0];
                if (IsHeaderRow(row, headerText)) continue;   // the header row itself
                var item = new Dictionary<string, string>();
                foreach (var col in cols)
                {
                    var v = col.Index < row.Length ? Text(row[col.Index]) : "";
                    if (v == "") continue;
                    item[col.Key] = v;
                }
                if (item.Count > 0) output.Add(item);
            }
            return output;
        }

        internal static bool IsHeaderRow(object[] row, string[] headerText)
        {
            if (row.Length != headerText.Length) return false;
            for (int i = 0; i < row.Length; i++) if (Text(row[i]) != headerText[i]) return false;
            return true;
        }

        // Rows of `values` (0-based, headerRow itself excluded) whose key cells match a picked row, every key of it.
        // Each needed column is put in canon form once, and the rows are grouped by the joined key of each distinct column set,
        // so the cost is rows x columns plus one lookup per pick (not picks x rows x columns).
        public static List<int> FindRowIndexes(object[][] values, int headerRow, IList<Dictionary<string, string>> picked)
        {
            values = values ?? new object[0][];
            var header = headerRow >= 0 && headerRow < values.Length && values[headerRow] != null ? values[headerRow] : new object[0];
            var headerCanon = header.Select(Canon).ToList();
            var colCanon = new Dictionary<int, string[]>();             // column index -> canon cell of every row
            Func<int, string[]> column = index =>
            {
                string[] cells;
                if (!colCanon.TryGetValue(index, out cells))
                {
                    cells = new string[values.Length];
                    for (int r = 0; r < values.Length; r++)
                    {
                        var row = values[r];
                        cells[r] = row != null && index < row.Length ? Canon(row[index]) : "";
                    }
                    colCanon[index] = cells;
                }
                return cells;
            };
            var groups = new Dictionary<string, Dictionary<string, List<int>>>();   // "i,j,..." column set -> joined canon values -> rows
            var found = new HashSet<int>();
            foreach (var pick in picked ?? new Dictionary<string, string>[0])
            {
                var wanted = new Dictionary<int, string>();             // column index -> canon value (first key naming a column wins)
                foreach (var kv in pick ?? new Dictionary<string, string>())
                {
                    if (string.IsNullOrEmpty(kv.Value)) continue;
                    var index = headerCanon.IndexOf(Canon(kv.Key));
                    if (index >= 0 && !wanted.ContainsKey(index)) wanted[index] = Canon(kv.Value);
                }
                if (wanted.Count == 0) continue;
                var cols = wanted.Keys.OrderBy(c => c).ToArray();
                var sig = string.Join(",", cols);
                Dictionary<string, List<int>> byKey;
                if (!groups.TryGetValue(sig, out byKey))
                {
                    var cells = cols.Select(column).ToArray();
                    byKey = new Dictionary<string, List<int>>();
                    for (int r = 0; r < values.Length; r++)
                    {
                        if (r == headerRow) continue;
                        var k = string.Join("\u0000", cells.Select(c => c[r]));   // canon text holds letters and digits only
                        List<int> list;
                        if (!byKey.TryGetValue(k, out list)) byKey[k] = list = new List<int>();
                        list.Add(r);
                    }
                    groups[sig] = byKey;
                }
                List<int> hits;
                if (byKey.TryGetValue(string.Join("\u0000", cols.Select(c => wanted[c])), out hits))
                    foreach (var r in hits) found.Add(r);
            }
            return found.OrderBy(r => r).ToList();
        }

        // Reverse match by value: rows of `values` (indexes within `values`, like FindRowIndexes; headerRow itself excluded) whose cell in
        // a key column (header canon-equal to a key attribute) is canon-equal to one of the picked values, whatever attribute the value
        // came from.  Picked values shorter than 3 characters after Canon are ignored.
        public static List<int> FindRowsByValues(object[][] values, int headerRow, IList<string> keys, IList<string> pickedValues)
        {
            values = values ?? new object[0][];
            var wanted = new HashSet<string>();
            foreach (var v in pickedValues ?? new string[0])
            {
                var c = Canon(v);
                if (c.Length >= 3) wanted.Add(c);
            }
            var found = new List<int>();
            if (wanted.Count == 0) return found;
            var keyCanon = new HashSet<string>((keys ?? new string[0]).Select(Canon));
            var header = headerRow >= 0 && headerRow < values.Length && values[headerRow] != null ? values[headerRow] : new object[0];
            var cols = new List<int>();
            for (int i = 0; i < header.Length; i++) if (keyCanon.Contains(Canon(header[i]))) cols.Add(i);
            for (int r = 0; r < values.Length; r++)
            {
                if (r == headerRow) continue;
                var row = values[r];
                if (row == null) continue;
                if (cols.Any(c => c < row.Length && wanted.Contains(Canon(row[c])))) found.Add(r);
            }
            return found;
        }

        // B value (trimmed) of the first "Ayarlar" row whose A cell is `name` (canon comparison); null when missing or empty.
        static string SettingValue(object[][] rows, string name)
        {
            var want = Canon(name);
            foreach (var row in rows ?? new object[0][])
            {
                if (Canon(row != null && row.Length > 0 ? row[0] : null) != want) continue;
                var v = Text(row.Length > 1 ? row[1] : null).Trim();
                return v == "" ? null : v;
            }
            return null;
        }

        // Rows of the "Ayarlar" sheet -> the server address (B of the row whose A is "Sunucu"), or null.
        public static string ReadServerSetting(object[][] rows) => SettingValue(rows, "Sunucu");

        // Rows of the "Ayarlar" sheet -> the data sheet name (B of the row whose A is "Sayfa"), or null.
        public static string ReadSheetSetting(object[][] rows) => SettingValue(rows, "Sayfa");

        // Whether `url` can be the viewer server address: an absolute http:// or https:// URL with a non-empty host.  Plain
        // http works here (an intranet server), unlike the Office Add-in, which needs https.  XLL only: no JavaScript twin.
        public static bool IsValidServerUrl(string url)
        {
            Uri uri;
            if (string.IsNullOrWhiteSpace(url) || !Uri.TryCreate(url.Trim(), UriKind.Absolute, out uri)) return false;
            if (uri.Scheme != Uri.UriSchemeHttp && uri.Scheme != Uri.UriSchemeHttps) return false;
            return !string.IsNullOrEmpty(uri.Host);
        }

        // Name of the sheet the add-in writes its "not found in any model" report to; never treated as data.
        public const string ReportSheetName = "Eşleşmeyenler";

        // Whether a selection on `sheetName` is sent to the viewer: never on the "Ayarlar" or report sheet; only on the "Sayfa" sheet
        // when one is set; on any sheet otherwise.  Names are compared in canon form.
        public static bool ShouldHandle(string sheetName, string settingSheet)
        {
            var name = Canon(sheetName);
            if (name == "AYARLAR" || name == Canon(ReportSheetName)) return false;
            if (string.IsNullOrEmpty(settingSheet)) return true;
            return name == Canon(settingSheet);
        }

        // Which sheet rows to read for a selection: the selected rows that lie inside the used range, below the header row,
        // at most `limit` of them.  All rows are 1-based Excel row numbers.  null when nothing is left.
        public static Window? SelectionWindow(int selRow, int selRows, int usedRow, int usedRows, int headerRow, int limit)
        {
            long start = Math.Max(Math.Max(selRow, usedRow), (long)headerRow + 1);
            long end = Math.Min((long)selRow + selRows, (long)usedRow + usedRows);   // exclusive
            if (end <= start) return null;
            long left = end - start;
            return new Window { Row = (int)start, Count = (int)Math.Min(left, limit), Capped = left > limit };
        }

        // Which columns of the used range to read for a selection: the selected columns inside the used range, so only the
        // headers the user actually selected count as keys (a whole-row selection keeps every column).  1-based Excel
        // columns in Window.Row / Window.Count; null when none.
        public static Window? ColumnWindow(int selCol, int selCols, int usedCol, int usedCols)
        {
            long start = Math.Max(selCol, usedCol);
            long end = Math.Min((long)selCol + selCols, (long)usedCol + usedCols);   // exclusive
            if (end <= start) return null;
            return new Window { Row = (int)start, Count = (int)(end - start), Capped = false };
        }
    }
}
