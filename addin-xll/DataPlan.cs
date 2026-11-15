// Pure planning for the Excel data features (colour from the Color column, writing model attributes, the unmatched-rows
// report, the self-update package check).  No Excel, no WebView2: the COM side reads and writes, this decides what.
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace KTechAddons
{
    public sealed class ColorRow
    {
        public int Row;                              // 1-based sheet row
        public string Color;                         // "#rrggbb"
        public string Text;                          // text of the row's Color cell (legend label)
        public Dictionary<string, string> Keys;      // key attribute -> cell text
    }

    public sealed class ColorGroup
    {
        public string Color;
        public string Label;
        public List<ColorRow> Rows = new List<ColorRow>();
    }

    public sealed class KeyedRow
    {
        public int Row;                              // 1-based sheet row
        public Dictionary<string, string> Keys;      // key attribute -> cell text (non-empty values only)
    }

    // The fill of a block of cells as Excel answers it: Mixed when the cells differ, else Color (BGR) or null for no fill.
    public struct BlockFill
    {
        public bool Mixed;
        public int? Color;
    }

    public sealed class HeaderCheck
    {
        // Every non-empty header cell: its text and the key attribute it names (null when it names none, or when an earlier
        // cell already names the same key: only the first such column is used).
        public List<KeyValuePair<string, string>> Cells = new List<KeyValuePair<string, string>>();
        public List<string> Missing = new List<string>();   // key attributes no header cell names
    }

    public struct RowSpan
    {
        public int First;    // 1-based sheet row
        public int Count;
    }

    public sealed class FetchedRow
    {
        public int Row;          // 1-based sheet row
        public object[] Values;  // aligned with the attribute names: double, string or null (nothing to write)
    }

    public struct CellWrite
    {
        public int Row;          // 1-based sheet row
        public object Value;     // double or string
    }

    public sealed class ColumnWrite
    {
        public int Column;       // 0-based within the used range's values
        public string Header;
        public bool IsNew;
        public List<CellWrite> Cells = new List<CellWrite>();
    }

    public sealed class WritePlan
    {
        public List<ColumnWrite> Columns = new List<ColumnWrite>();
        public int Cells;        // cells that will be written
        public int Overwrites;   // of those, cells that are not empty now
    }

    public sealed class ReportRow
    {
        public int Row;
        public Dictionary<string, string> Keys;
        public List<KeyValuePair<string, string>> Missing;   // key attribute, value found in no model
    }

    public static class DataPlan
    {
        // Index of the Color column (header canon COLOR, or RENK, the Turkish header); -1 when there is none.
        public static int FindColorColumn(object[] header)
        {
            if (header == null) return -1;
            for (int i = 0; i < header.Length; i++)
            {
                var c = Bridge.Canon(header[i]);
                if (c == "COLOR" || c == "RENK") return i;
            }
            return -1;
        }

        // Excel colours are BGR integers (red in the low byte); a cell without fill (null) counts as white.
        public static string HexFromOle(int? oleColor)
        {
            if (oleColor == null) return "#ffffff";
            int c = oleColor.Value;
            return "#" + (c & 0xFF).ToString("x2") + ((c >> 8) & 0xFF).ToString("x2") + ((c >> 16) & 0xFF).ToString("x2");
        }

        // Rows of a used range's values (values[0] is the header, on sheet row usedRow) with at least one key value: the
        // sheet row and its key cells as RowsFromRange gives them.  A repeat of the header row is skipped.
        public static List<KeyedRow> KeyedRows(object[][] values, int usedRow, IList<string> keyAttributes)
        {
            var output = new List<KeyedRow>();
            if (values == null || values.Length == 0) return output;
            var header = values[0] ?? new object[0];
            var cols = Bridge.KeyColumns(header, keyAttributes);
            if (cols.Count == 0) return output;
            var headerText = header.Select(Bridge.Text).ToArray();
            for (int i = 1; i < values.Length; i++)
            {
                var row = values[i] ?? new object[0];
                if (Bridge.IsHeaderRow(row, headerText)) continue;
                Dictionary<string, string> keys = null;
                foreach (var col in cols)
                {
                    var v = col.Index < row.Length ? Bridge.Text(row[col.Index]) : "";
                    if (v == "") continue;
                    if (keys == null) keys = new Dictionary<string, string>();
                    keys[col.Key] = v;
                }
                if (keys != null) output.Add(new KeyedRow { Row = usedRow + i, Keys = keys });
            }
            return output;
        }

        // The fill of `count` consecutive cells (offsets 0 .. count-1), read a block at a time: chunks of `chunk` cells, and a
        // chunk that answers Mixed is halved until its parts answer one fill (a single cell that still answers Mixed counts as
        // no fill).  Colours come in runs, so this takes far fewer reads than one per cell.  read(offset, length).
        public static int?[] FillsByBlocks(int count, int chunk, Func<int, int, BlockFill> read)
        {
            var fills = new int?[Math.Max(0, count)];
            chunk = Math.Max(1, chunk);
            for (int start = 0; start < count; start += chunk) Fill(fills, start, Math.Min(chunk, count - start), read);
            return fills;
        }

        static void Fill(int?[] fills, int start, int length, Func<int, int, BlockFill> read)
        {
            var b = read(start, length);
            if (b.Mixed && length > 1)
            {
                int half = length / 2;
                Fill(fills, start, half, read);
                Fill(fills, start + half, length - half, read);
                return;
            }
            var color = b.Mixed ? null : b.Color;
            for (int i = 0; i < length; i++) fills[start + i] = color;
        }

        // Which header cells name a key attribute (canon comparison, as Bridge.HasKeyColumn) and which keys none names.
        public static HeaderCheck CheckHeader(object[] header, IList<string> keyAttributes)
        {
            var check = new HeaderCheck();
            var h = header ?? new object[0];
            var byIndex = Bridge.KeyColumns(h, keyAttributes).ToDictionary(c => c.Index, c => c.Key);
            for (int i = 0; i < h.Length; i++)
            {
                var text = Bridge.Text(h[i]).Trim();
                if (text.Length == 0) continue;
                string key;
                check.Cells.Add(new KeyValuePair<string, string>(text, byIndex.TryGetValue(i, out key) ? key : null));
            }
            var named = new HashSet<string>(byIndex.Values.Select(Bridge.Canon));
            var seen = new HashSet<string>();
            foreach (var k in keyAttributes ?? new string[0])
            {
                var c = Bridge.Canon(k);
                if (c.Length == 0 || named.Contains(c) || !seen.Add(c)) continue;
                check.Missing.Add(k);
            }
            return check;
        }

        // Rows by fill colour, in first-seen order.  The legend label is the Color cells' text when every row of the group
        // carries the same non-empty text (canon-equal, first spelling); otherwise the upper-case colour code, and white
        // is "Renksiz".
        public static List<ColorGroup> GroupByColor(IList<ColorRow> rows)
        {
            var groups = new List<ColorGroup>();
            var byColor = new Dictionary<string, ColorGroup>(StringComparer.OrdinalIgnoreCase);
            foreach (var r in rows)
            {
                ColorGroup g;
                if (!byColor.TryGetValue(r.Color, out g))
                {
                    g = new ColorGroup { Color = r.Color };
                    byColor[r.Color] = g;
                    groups.Add(g);
                }
                g.Rows.Add(r);
            }
            foreach (var g in groups)
            {
                var first = g.Rows[0].Text;
                var firstCanon = Bridge.Canon(first);
                bool common = firstCanon.Length > 0 && g.Rows.All(r => Bridge.Canon(r.Text) == firstCanon);
                if (common) g.Label = first;
                else if (string.Equals(g.Color, "#ffffff", StringComparison.OrdinalIgnoreCase)) g.Label = "Renksiz";
                else g.Label = g.Color.ToUpperInvariant();
            }
            return groups;
        }

        // The selected sheet rows: the union of the areas, without hidden rows and the header row, inside
        // headerRow + 1 .. lastRow, ascending.  An area is cut to that range first, so a whole-column selection is cheap.
        public static List<int> SelectedRows(IList<RowSpan> areas, ISet<int> hiddenRows, int headerRow, int lastRow)
        {
            var rows = new SortedSet<int>();
            long min = (long)headerRow + 1;
            foreach (var a in areas)
            {
                long from = Math.Max(a.First, min);
                long to = Math.Min((long)a.First + a.Count - 1, lastRow);
                for (long r = from; r <= to; r++)
                    if (hiddenRows == null || !hiddenRows.Contains((int)r)) rows.Add((int)r);
            }
            return rows.ToList();
        }

        // Which cells of the sheet to write for the fetched attribute values.  used[0] is the header row and lies on sheet
        // row usedRow.  For each attribute the column whose header has the same canon form is used (the first one), else a
        // new column is appended right of the used values (in attrNames order; one with nothing to write is not added).
        // Attributes that are key attributes are never written.  A null value, a value equal to the cell's (numbers within
        // 1e-9, text ordinal) and an empty text onto an empty cell are no writes; Overwrites counts writes onto filled cells.
        public static WritePlan PlanWrite(object[][] used, int usedRow, IList<string> keyAttributes, IList<string> attrNames,
            IList<FetchedRow> rows)
        {
            var plan = new WritePlan();
            var keys = new HashSet<string>(keyAttributes.Select(Bridge.Canon));
            var header = used.Length > 0 ? used[0] : new object[0];
            int width = used.Length == 0 ? 0 : used.Max(r => r == null ? 0 : r.Length);
            int nextNew = width;
            var done = new HashSet<string>();
            for (int a = 0; a < attrNames.Count; a++)
            {
                var name = attrNames[a];
                var canon = Bridge.Canon(name);
                if (canon.Length == 0 || keys.Contains(canon) || !done.Add(canon)) continue;
                int col = -1;
                for (int c = 0; c < header.Length; c++)
                    if (Bridge.Canon(header[c]) == canon) { col = c; break; }
                var cw = new ColumnWrite { Column = col >= 0 ? col : nextNew, Header = name, IsNew = col < 0 };
                foreach (var fr in rows)
                {
                    if (fr.Values == null || a >= fr.Values.Length || IsBlank(fr.Values[a])) continue;     // nothing from the model never erases a cell
                    int index = fr.Row - usedRow;
                    if (index < 1) continue;                        // above the data: the header and what lies over it stay
                    object current = null;
                    if (index < used.Length && used[index] != null && col >= 0 && col < used[index].Length) current = used[index][col];
                    var value = fr.Values[a];
                    if (Unchanged(current, value)) continue;
                    cw.Cells.Add(new CellWrite { Row = fr.Row, Value = value });
                    plan.Cells++;
                    if (!IsEmpty(current)) plan.Overwrites++;
                }
                if (cw.Cells.Count == 0) continue;
                if (cw.IsNew) nextNew++;
                plan.Columns.Add(cw);
            }
            return plan;
        }

        static bool IsBlank(object v) => v == null || (v is string && string.IsNullOrWhiteSpace((string)v));

        static bool IsEmpty(object v) => v == null || (v is string && ((string)v).Length == 0);

        static bool Unchanged(object current, object value)
        {
            if (IsEmpty(current)) return IsEmpty(value);
            var s = value as string;
            if (s != null) return current is string && string.Equals((string)current, s, StringComparison.Ordinal);
            if (value is double && (current is double || current is int || current is float || current is decimal || current is long))
                return Math.Abs(Convert.ToDouble(current, CultureInfo.InvariantCulture) - (double)value) <= 1e-9;
            return false;
        }

        // Header lines of the report sheet: date, data sheet, "N / M satir eslesmedi" and the limitation note.
        public static string[] ReportHeader(DateTime when, string sheet, int unmatched, int total)
        {
            return new[]
            {
                "Tarih: " + when.ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture),
                "Veri sayfası: " + sheet,
                unmatched.ToString(CultureInfo.InvariantCulture) + " / " + total.ToString(CultureInfo.InvariantCulture) + " satır eşleşmedi",
                "Not: değerlerinin hepsi modellerde bulunan ama farklı bileşenlerde olan satırlar burada listelenmez (bunun için modellerin yüklenmesi gerekir).",
            };
        }

        // One report line: the sheet row, the row's key values in keyOrder (empty when it has none), what was not found.
        public static object[] ReportLine(ReportRow r, IList<string> keyOrder)
        {
            var line = new object[keyOrder.Count + 2];
            line[0] = r.Row;
            for (int i = 0; i < keyOrder.Count; i++)
            {
                string v;
                line[i + 1] = r.Keys != null && r.Keys.TryGetValue(keyOrder[i], out v) && v != null ? v : "";
            }
            line[keyOrder.Count + 1] = r.Missing == null ? "" : string.Join("; ", r.Missing.Select(m => m.Key + ": " + m.Value));
            return line;
        }

        public static bool IsNewerVersion(string latest, string current)
        {
            Version l, c;
            return Version.TryParse(latest, out l) && Version.TryParse(current, out c) && l > c;
        }

        static readonly string[] ExpectedPackageFiles =
        {
            "K-Tech_addons-AddIn-packed.xll", "K-Tech_addons-AddIn64-packed.xll", "x86/WebView2Loader.dll", "x64/WebView2Loader.dll",
            "kur.bat", "kaldir.bat", "guncelle.ps1",
        };

        // What is wrong with the entries of a downloaded update package: expected files that are missing and entries that
        // could land outside the staging folder (rooted, a ".." segment, a drive letter).  Empty = fine; other files
        // (OKUBENI.txt, ...) are allowed.  Names may use / or \ and are compared without case.
        public static List<string> PackageProblems(IEnumerable<string> entryNames)
        {
            var problems = new List<string>();
            var present = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var raw in entryNames)
            {
                var name = (raw ?? "").Replace('\\', '/');
                bool rooted = name.StartsWith("/", StringComparison.Ordinal);
                bool drive = name.Length >= 2 && name[1] == ':';
                bool dots = name.Split('/').Any(seg => seg == "..");
                if (rooted || drive || dots) problems.Add("Güvenli olmayan dosya yolu: " + raw);
                else present.Add(name);
            }
            foreach (var f in ExpectedPackageFiles)
                if (!present.Contains(f)) problems.Add("Pakette eksik dosya: " + f);
            return problems;
        }
    }
}
