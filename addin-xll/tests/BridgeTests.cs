// Tests of the pure add-in logic (Bridge.cs), mirroring test/addin-logic.test.mjs.  No test framework: Main returns 1 on failure.
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using KTechAddons;

namespace KTechAddons.Tests
{
    internal static class BridgeTests
    {
        static readonly string[] Keys = { "Pipeline Reference", "UID", "Name" };
        static int passed, failed;

        static void Check(string name, bool ok)
        {
            if (ok) passed++;
            else { failed++; Console.WriteLine("FAIL: " + name); }
        }

        static Dictionary<string, string> D(params string[] kv)
        {
            var d = new Dictionary<string, string>();
            for (int i = 0; i < kv.Length; i += 2) d[kv[i]] = kv[i + 1];
            return d;
        }

        static bool Same(List<Dictionary<string, string>> actual, params Dictionary<string, string>[] expected)
        {
            if (actual.Count != expected.Length) return false;
            for (int i = 0; i < expected.Length; i++)
            {
                if (actual[i].Count != expected[i].Count) return false;
                foreach (var kv in expected[i])
                {
                    string v;
                    if (!actual[i].TryGetValue(kv.Key, out v) || v != kv.Value) return false;
                }
            }
            return true;
        }

        static bool Same(List<int> actual, params int[] expected) => actual.SequenceEqual(expected);

        static object[] R(params object[] cells) => cells;

        static int Main()
        {
            try { Run(); RunData(); }
            catch (Exception e) { failed++; Console.WriteLine("FAIL: unexpected exception: " + e); }
            Console.WriteLine("BridgeTests: " + passed + " passed, " + failed + " failed");
            return failed == 0 ? 0 : 1;
        }

        static void Run()
        {
            // Canon
            Check("Canon strips punctuation and upper-cases", Bridge.Canon("Pipeline-Reference") == "PIPELINEREFERENCE");
            Check("Canon keeps digits", Bridge.Canon("Pipeline-Reference_1") == "PIPELINEREFERENCE1");
            Check("Canon(null) is empty", Bridge.Canon(null) == "");
            Check("Canon of a number uses its text form", Bridge.Canon(12345.0) == "12345");

            // RowsFromRange
            Check("RowsFromRange: numbers become text, only key columns are kept",
                Same(Bridge.RowsFromRange(R("Pipeline Reference", "Other"), new[] { R(1234.0, "x") }, Keys),
                     D("Pipeline Reference", "1234")));
            Check("RowsFromRange: 12345 becomes \"12345\"",
                Same(Bridge.RowsFromRange(R("UID"), new[] { R(12345.0) }, Keys), D("UID", "12345")));
            Check("RowsFromRange: fractions and integers keep their round-trip text",
                Same(Bridge.RowsFromRange(R("UID"), new[] { R(0.1), R(12) }, Keys), D("UID", "0.1"), D("UID", "12")));
            var header = R("Pipeline Reference", "Name");
            Check("RowsFromRange: header row inside the selection is skipped",
                Same(Bridge.RowsFromRange(header, new[] { R("Pipeline Reference", "Name"), R("P-1", "a") }, Keys),
                     D("Pipeline Reference", "P-1", "Name", "a")));
            Check("RowsFromRange: rows with every key empty are skipped",
                Same(Bridge.RowsFromRange(R("UID", "Name"), new[] { R("", null), R("u1", "") }, Keys), D("UID", "u1")));
            Check("RowsFromRange: Uid and UID are one key, first column wins",
                Same(Bridge.RowsFromRange(R("Uid", "UID"), new[] { R("first", "second") }, Keys), D("UID", "first")));
            Check("RowsFromRange: no key column gives no rows",
                Bridge.RowsFromRange(R("Foo"), new[] { R("a") }, Keys).Count == 0);
            Check("RowsFromRange: a row shorter than the header reads empty cells",
                Same(Bridge.RowsFromRange(R("Name", "UID"), new[] { R("a") }, Keys), D("Name", "a")));

            // HasKeyColumn
            Check("HasKeyColumn: canon match is true", Bridge.HasKeyColumn(R("foo", "pipeline-reference"), Keys));
            Check("HasKeyColumn: no key column is false", !Bridge.HasKeyColumn(R("foo", "bar"), Keys));
            Check("HasKeyColumn: empty header is false", !Bridge.HasKeyColumn(new object[0], Keys));

            // ColumnWindow (1-based Excel columns): used range C..G
            Check("ColumnWindow: one cell in D", Bridge.ColumnWindow(4, 1, 3, 5).Value.Row == 4 && Bridge.ColumnWindow(4, 1, 3, 5).Value.Count == 1);
            Check("ColumnWindow: whole row keeps C..G", Bridge.ColumnWindow(1, 16384, 3, 5).Value.Row == 3 && Bridge.ColumnWindow(1, 16384, 3, 5).Value.Count == 5);
            Check("ColumnWindow: runs past the end", Bridge.ColumnWindow(6, 10, 3, 5).Value.Row == 6 && Bridge.ColumnWindow(6, 10, 3, 5).Value.Count == 2);
            Check("ColumnWindow: outside gives null", Bridge.ColumnWindow(10, 2, 3, 5) == null);

            // SelectionWindow (1-based Excel rows)
            Check("SelectionWindow: only the header gives null", Bridge.SelectionWindow(1, 1, 1, 10, 1, 500) == null);
            var w = Bridge.SelectionWindow(3, 5, 1, 10, 1, 500);
            Check("SelectionWindow: inside the used range", w.HasValue && w.Value.Row == 3 && w.Value.Count == 5 && !w.Value.Capped);
            w = Bridge.SelectionWindow(1, 1048576, 1, 10, 1, 500);
            Check("SelectionWindow: whole column clips to the used range below the header",
                w.HasValue && w.Value.Row == 2 && w.Value.Count == 9 && !w.Value.Capped);
            w = Bridge.SelectionWindow(2, 2000, 1, 2000, 1, 500);
            Check("SelectionWindow: caps the count", w.HasValue && w.Value.Row == 2 && w.Value.Count == 500 && w.Value.Capped);
            w = Bridge.SelectionWindow(11, 100, 3, 10, 3, 500);
            Check("SelectionWindow: clips the end to the used range", w.HasValue && w.Value.Row == 11 && w.Value.Count == 2 && !w.Value.Capped);
            Check("SelectionWindow: outside the used range gives null", Bridge.SelectionWindow(21, 3, 3, 10, 3, 500) == null);

            // FindRowIndexes
            var values = new[] { R("Pipeline Reference", "x"), R("P-1", 1.0), R("P-2", 2.0), R("p 1", 3.0) };
            Check("FindRowIndexes: every matching row, header excluded",
                Same(Bridge.FindRowIndexes(values, 0, new[] { D("Pipeline Reference", "P-1") }), 1, 3));
            var v2 = new[] { R("UID", "Name"), R("u1", "a"), R("u1", "b") };
            Check("FindRowIndexes: all keys of the picked row must match",
                Same(Bridge.FindRowIndexes(v2, 0, new[] { D("UID", "u1", "Name", "b") }), 2));
            Check("FindRowIndexes: no key column gives an empty list",
                Bridge.FindRowIndexes(v2, 0, new[] { D("Missing", "u1") }).Count == 0);
            Check("FindRowIndexes: numeric cells match their text",
                Same(Bridge.FindRowIndexes(new[] { R("UID"), R(12345.0) }, 0, new[] { D("UID", "12345") }), 1));

            // FindRowsByValues
            var rv = new[] { R("ISOKEY-Unique", "Note"), R("L-U1", "x"), R("L-U2", "L-U1") };
            var rvKeys = new[] { "ISOKEY-Unique" };
            Check("FindRowsByValues: key columns only, the Note column is not searched",
                Same(Bridge.FindRowsByValues(rv, 0, rvKeys, new[] { "L-U1" }), 1));
            Check("FindRowsByValues: values shorter than 3 characters are ignored",
                Bridge.FindRowsByValues(rv, 0, rvKeys, new[] { "1", "DN" }).Count == 0);
            Check("FindRowsByValues: canon equality",
                Same(Bridge.FindRowsByValues(rv, 0, rvKeys, new[] { "l u2" }), 2));

            var big = new List<object[]> { R("Pipeline Reference", "UID", "Name") };
            for (int i = 0; i < 50000; i++) big.Add(R("P-" + i, "U-" + i, "N-" + (i % 7)));
            big.Add(R("p 25", "u_25", "n-4"));                                   // a second row for the pick of row 25 (canon equal)
            var picks = new List<Dictionary<string, string>>();
            for (int k = 0; k < 2000; k++) picks.Add(D("Pipeline Reference", "P-" + k * 25, "UID", "U-" + k * 25, "Name", "N-" + (k * 25 % 7)));
            picks.Add(D("UID", "U-3"));                                          // another column set
            var sw = Stopwatch.StartNew();
            var hits = Bridge.FindRowIndexes(big.ToArray(), 0, picks);
            sw.Stop();
            var expected = Enumerable.Range(0, 2000).Select(k => k * 25 + 1).Concat(new[] { 4, 50001 }).OrderBy(x => x).ToArray();
            Check("FindRowIndexes: 2,000 picks over 50,000 rows x 3 columns are all found", Same(hits, expected));
            Check("FindRowIndexes: 2,000 picks over 50,000 rows x 3 columns under 3 s (took " + sw.ElapsedMilliseconds + " ms)",
                sw.ElapsedMilliseconds < 3000);

            // ReadServerSetting / ReadSheetSetting
            Check("ReadServerSetting: trimmed B of the Sunucu row",
                Bridge.ReadServerSetting(new[] { R("Sayfa", ""), R("Sunucu", "  https://x.example  ") }) == "https://x.example");
            Check("ReadServerSetting: missing row gives null", Bridge.ReadServerSetting(new[] { R("Sayfa", "S1") }) == null);
            Check("ReadServerSetting: empty B gives null", Bridge.ReadServerSetting(new[] { R("Sunucu", "") }) == null);
            Check("ReadServerSetting: no rows gives null", Bridge.ReadServerSetting(new object[0][]) == null);
            Check("ReadServerSetting: null gives null", Bridge.ReadServerSetting(null) == null);
            Check("ReadSheetSetting: canon match of A, trimmed B",
                Bridge.ReadSheetSetting(new[] { R("Sunucu", "https://x.example"), R(" sayfa ", "  Veri 2  ") }) == "Veri 2");
            Check("ReadSheetSetting: empty B gives null", Bridge.ReadSheetSetting(new[] { R("Sayfa", "") }) == null);
            Check("ReadSheetSetting: missing row gives null", Bridge.ReadSheetSetting(new[] { R("Sunucu", "x") }) == null);

            // IsValidServerUrl (Ruling X10: any absolute http:// or https:// address with a host)
            foreach (var url in new[] { "http://sunucu", "https://sunucu:8443/", "http://localhost:3002", "  https://model.firma.com  " })
                Check("IsValidServerUrl accepts " + url.Trim(), Bridge.IsValidServerUrl(url));
            foreach (var url in new[] { "ftp://x", "sunucu", "http://", "http:///path", "", null, "file:///C:/x" })
                Check("IsValidServerUrl rejects " + (url == null ? "null" : "\"" + url + "\""), !Bridge.IsValidServerUrl(url));

            // ShouldHandle (Ruling X4: ("VERI", "veri") replaces ("veri", "VERİ"); the dotted İ is not folded, as in the JS canon)
            Check("ShouldHandle: the Ayarlar sheet is never data", !Bridge.ShouldHandle("Ayarlar", null));
            Check("ShouldHandle: the Sayfa sheet itself", Bridge.ShouldHandle("Veri", "Veri"));
            Check("ShouldHandle: another sheet when Sayfa is set", !Bridge.ShouldHandle("Diğer", "Veri"));
            Check("ShouldHandle: any sheet when Sayfa is not set", Bridge.ShouldHandle("Veri", null));
            Check("ShouldHandle: canon comparison of the names", Bridge.ShouldHandle("VERI", "veri"));
            Check("ShouldHandle: Ayarlar in another spelling is never data", !Bridge.ShouldHandle("ayarlar", "Ayarlar"));

            // DefaultKeyAttributes
            Check("DefaultKeyAttributes is the shared default list", Bridge.DefaultKeyAttributes.SequenceEqual(new[] {
                "Pipeline Reference", "Unique Spool", "SpoolNumber", "ISOKEY-Unique", "ISOKEY-SPL", "TestPackage", "UniqueNumbers",
                "Test Company", "Montage Company", "CWA", }));
        }

        static ColorRow CR(int row, string color, string text) => new ColorRow { Row = row, Color = color, Text = text, Keys = new Dictionary<string, string>() };

        static FetchedRow F(int row, params object[] values) => new FetchedRow { Row = row, Values = values };

        static ColumnWrite Col(WritePlan p, string header) => p.Columns.FirstOrDefault(c => c.Header == header);

        // Colour, fetch planning, report, update helpers and the sheet cache (DataPlan.cs, SheetCache.cs).
        static void RunData()
        {
            // FindColorColumn
            Check("FindColorColumn: COLOR header", DataPlan.FindColorColumn(new object[] { "A", "Color", "B" }) == 1);
            Check("FindColorColumn: Renk header, canon", DataPlan.FindColorColumn(new object[] { "A", " renk ", "B" }) == 1);
            Check("FindColorColumn: first of two", DataPlan.FindColorColumn(new object[] { "Renk", "Color" }) == 0);
            Check("FindColorColumn: none", DataPlan.FindColorColumn(new object[] { "A", "B", null }) == -1);

            // HexFromOle
            Check("HexFromOle: BGR 0x0050B0", DataPlan.HexFromOle(0x0050B0) == "#b05000");
            Check("HexFromOle: null is white", DataPlan.HexFromOle(null) == "#ffffff");
            Check("HexFromOle: 0xFFFFFF is white", DataPlan.HexFromOle(0xFFFFFF) == "#ffffff");

            // GroupByColor
            var groups = DataPlan.GroupByColor(new[] {
                CR(2, "#00B050", "Montajlı"), CR(3, "#ffffff", ""), CR(4, "#00b050", "montajlı"), CR(5, "#FF0000", "A"),
                CR(6, "#FF0000", "B"), CR(7, "#ffffff", ""), CR(8, "#FFFF00", "Sipariş") });
            Check("GroupByColor: first-seen order, case-insensitive colour",
                groups.Count == 4 && groups[0].Rows.Count == 2 && groups[1].Rows.Count == 2 && groups[2].Rows.Count == 2);
            Check("GroupByColor: common text is the label (first spelling)", groups[0].Label == "Montajlı");
            Check("GroupByColor: white without text is Renksiz", groups[1].Label == "Renksiz");
            Check("GroupByColor: mixed text gives the upper-case colour", groups[2].Label == "#FF0000");
            Check("GroupByColor: single row text", groups[3].Label == "Sipariş");
            var mixedWhite = DataPlan.GroupByColor(new[] { CR(1, "#ffffff", "x"), CR(2, "#ffffff", "y") });
            Check("GroupByColor: white with mixed text is Renksiz", mixedWhite[0].Label == "Renksiz");
            var partial = DataPlan.GroupByColor(new[] { CR(1, "#00b050", "Montajlı"), CR(2, "#00b050", "") });
            Check("GroupByColor: an empty text among rows gives the colour", partial[0].Label == "#00B050");
            Check("GroupByColor: no rows", DataPlan.GroupByColor(new ColorRow[0]).Count == 0);

            // SelectedRows
            var sel = DataPlan.SelectedRows(new[] { new RowSpan { First = 5, Count = 3 }, new RowSpan { First = 9, Count = 2 } },
                new HashSet<int> { 6 }, 1, 100);
            Check("SelectedRows: areas 5-7 and 9-10 without hidden 6", Same(sel, 5, 7, 9, 10));
            var withHeader = DataPlan.SelectedRows(new[] { new RowSpan { First = 1, Count = 4 } }, new HashSet<int>(), 1, 100);
            Check("SelectedRows: an area containing the header drops it", Same(withHeader, 2, 3, 4));
            var overlap = DataPlan.SelectedRows(new[] { new RowSpan { First = 3, Count = 3 }, new RowSpan { First = 4, Count = 5 } },
                new HashSet<int>(), 1, 6);
            Check("SelectedRows: overlap is a union, cut at the last row", Same(overlap, 3, 4, 5, 6));
            var whole = DataPlan.SelectedRows(new[] { new RowSpan { First = 1, Count = 1048576 } }, new HashSet<int> { 3 }, 1, 5);
            Check("SelectedRows: a whole column is cut to the used rows", Same(whole, 2, 4, 5));
            Check("SelectedRows: nothing", DataPlan.SelectedRows(new RowSpan[0], new HashSet<int>(), 1, 5).Count == 0);

            RunShowSelection();
            RunColorScope();
            RunLargeSheet();

            // PlanWrite: used[0] is the header and sits on sheet row 10
            var used = new[] {
                R("Pipeline Reference", "WEIGHT", "Not", "WEIGHT"),
                R("L1", 5.0, "x", null),
                R("L2", null, null, null),
                R("L3", 7.0, "", null) };
            var plan = DataPlan.PlanWrite(used, 10, new[] { "Pipeline Reference" }, new[] { "Weight", "Pipeline-Reference", "Ağırlık", "Not" },
                new[] { F(11, 5.0 + 1e-12, "yeni", 2.5, "x"), F(12, 3.0, "k", null, null), F(13, 9.0, "z", 1.0, "q"), F(14, null, null, null, null) });
            var w = Col(plan, "Weight");
            Check("PlanWrite: the first of two WEIGHT headers is reused", w != null && !w.IsNew && w.Column == 1);
            Check("PlanWrite: unchanged number within 1e-9 and null are not written",
                w != null && w.Cells.Count == 2 && w.Cells[0].Row == 12 && w.Cells[1].Row == 13 && (double)w.Cells[1].Value == 9.0);
            Check("PlanWrite: key attribute is skipped", plan.Columns.All(c => Bridge.Canon(c.Header) != "PIPELINEREFERENCE"));
            var wNew = Col(plan, "Ağırlık");
            Check("PlanWrite: missing column appended at used width", wNew != null && wNew.IsNew && wNew.Column == 4
                && wNew.Cells.Count == 2 && wNew.Cells[0].Row == 11 && (double)wNew.Cells[0].Value == 2.5 && wNew.Cells[1].Row == 13);
            var not = Col(plan, "Not");
            Check("PlanWrite: unchanged text is not written", not != null && !not.IsNew && not.Column == 2
                && not.Cells.Count == 1 && (string)not.Cells[0].Value == "q" && not.Cells[0].Row == 13);
            Check("PlanWrite: cell total", plan.Cells == 5 && plan.Columns.Count == 3);
            Check("PlanWrite: only the non-empty cell that changes is an overwrite (row 13 weight 7 -> 9)", plan.Overwrites == 1);
            var second = DataPlan.PlanWrite(used, 10, new string[0], new[] { "N1", "N2" }, new[] { F(11, null, "a"), F(12, "b", "c") });
            Check("PlanWrite: new columns in attrNames order", second.Columns.Count == 2 && second.Columns[0].Column == 4 && second.Columns[1].Column == 5);
            var gap = DataPlan.PlanWrite(used, 10, new string[0], new[] { "N1", "N2" }, new[] { F(11, null, "a") });
            Check("PlanWrite: a new column with nothing to write is not added", gap.Columns.Count == 1 && gap.Columns[0].Header == "N2" && gap.Columns[0].Column == 4);
            var beyond = DataPlan.PlanWrite(used, 10, new string[0], new[] { "WEIGHT" }, new[] { F(20, 1.0), F(9, 2.0) });
            Check("PlanWrite: rows below the used range write onto empty cells, rows above are ignored",
                beyond.Cells == 1 && beyond.Overwrites == 0 && beyond.Columns[0].Cells[0].Row == 20);

            var blank = DataPlan.PlanWrite(used, 10, new string[0], new[] { "Not" }, new[] { F(11, ""), F(13, "  ") });
            Check("PlanWrite: an empty or blank value never erases a filled cell", blank.Cells == 0 && blank.Overwrites == 0 && blank.Columns.Count == 0);

            // ReportHeader / ReportLine
            var head = DataPlan.ReportHeader(new DateTime(2026, 11, 15, 9, 5, 0), "Veri", 3, 120);
            Check("ReportHeader: date, sheet, count, limitation note",
                head.Length == 4 && head[0].Contains("2026-11-15 09:05") && head[1].Contains("Veri") && head[2] == "3 / 120 satır eşleşmedi"
                && head[3].Contains("farklı bileşenlerde"));
            var line = DataPlan.ReportLine(new ReportRow {
                Row = 7, Keys = D("ISOKEY-Unique", "12-ABC-003", "UID", "u1"),
                Missing = new List<KeyValuePair<string, string>> {
                    new KeyValuePair<string, string>("ISOKEY-Unique", "12-ABC-003"), new KeyValuePair<string, string>("UID", "u1") } },
                new[] { "UID", "Name", "ISOKEY-Unique" });
            Check("ReportLine: row, key values in order, missing text",
                line.Length == 5 && (int)line[0] == 7 && (string)line[1] == "u1" && (string)line[2] == "" && (string)line[3] == "12-ABC-003"
                && (string)line[4] == "ISOKEY-Unique: 12-ABC-003; UID: u1");

            // IsNewerVersion
            Check("IsNewerVersion: newer", DataPlan.IsNewerVersion("1.2.1", "1.2.0"));
            Check("IsNewerVersion: equal", !DataPlan.IsNewerVersion("1.2.0", "1.2.0"));
            Check("IsNewerVersion: older", !DataPlan.IsNewerVersion("1.1.9", "1.2.0"));
            Check("IsNewerVersion: 1.10 beats 1.9", DataPlan.IsNewerVersion("1.10.0", "1.9.0"));
            Check("IsNewerVersion: unparsable latest", !DataPlan.IsNewerVersion("x", "1.2.0"));
            Check("IsNewerVersion: unparsable current", !DataPlan.IsNewerVersion("1.2.1", null));

            // PackageProblems
            var full = new[] { "K-Tech_addons-AddIn-packed.xll", "K-Tech_addons-AddIn64-packed.xll", "x86/WebView2Loader.dll",
                "x64\\WebView2Loader.dll", "KUR.BAT", "kaldir.bat", "guncelle.ps1", "OKUBENI.txt" };
            Check("PackageProblems: full list (mixed separators, case) is OK", DataPlan.PackageProblems(full).Count == 0);
            Check("PackageProblems: missing guncelle.ps1", DataPlan.PackageProblems(full.Where(n => n != "guncelle.ps1")).Count == 1);
            Check("PackageProblems: ..\\kur.bat", DataPlan.PackageProblems(full.Concat(new[] { "..\\kur.bat" })).Count == 1);
            Check("PackageProblems: sub/../x", DataPlan.PackageProblems(full.Concat(new[] { "sub/../x.dll" })).Count == 1);
            Check("PackageProblems: C:\\x.dll", DataPlan.PackageProblems(full.Concat(new[] { "C:\\x.dll" })).Count == 1);
            Check("PackageProblems: /abs", DataPlan.PackageProblems(full.Concat(new[] { "/abs" })).Count == 1);
            Check("PackageProblems: empty package lists all seven", DataPlan.PackageProblems(new string[0]).Count == 7);

            // StageEntryPath
            var stageDir = @"C:\Users\u\AppData\Local\K-Tech_addons-update\1.2.1";
            Check("StageEntryPath: a file lands inside the stage",
                DataPlan.StageEntryPath(stageDir, "kur.bat") == stageDir + @"\kur.bat");
            Check("StageEntryPath: / becomes \\", DataPlan.StageEntryPath(stageDir + @"\", "x64/WebView2Loader.dll") == stageDir + @"\x64\WebView2Loader.dll");
            Check("StageEntryPath: a folder entry", DataPlan.StageEntryPath(stageDir, "x86/") == stageDir + @"\x86\");
            Check("StageEntryPath: .. out of the stage", DataPlan.StageEntryPath(stageDir, "../kur.bat") == null);
            Check("StageEntryPath: .. into a sibling with the same prefix", DataPlan.StageEntryPath(stageDir, @"..\1.2.10\kur.bat") == null);
            Check("StageEntryPath: rooted", DataPlan.StageEntryPath(stageDir, @"\Windows\x.dll") == null && DataPlan.StageEntryPath(stageDir, "/x.dll") == null);
            Check("StageEntryPath: a drive", DataPlan.StageEntryPath(stageDir, @"D:\x.dll") == null);
            Check("StageEntryPath: a colon anywhere (stream)", DataPlan.StageEntryPath(stageDir, "kur.bat:evil") == null);
            Check("StageEntryPath: the stage itself", DataPlan.StageEntryPath(stageDir, "./") == null && DataPlan.StageEntryPath(stageDir, "") == null);
            Check("StageEntryPath: an invalid name", DataPlan.StageEntryPath(stageDir, "a|b") == null);

            // SheetCache
            var cache = new SheetCache();
            int reads = 0;
            Func<object[][]> read = () => { reads++; return new[] { R(reads) }; };
            var a1 = cache.Get("wb|A", "A1:B2", read);
            var a2 = cache.Get("wb|A", "A1:B2", read);
            Check("SheetCache: same address is served from the cache", reads == 1 && ReferenceEquals(a1, a2) && cache.Version("wb|A") == 0);
            cache.Get("wb|A", "A1:B3", read);
            Check("SheetCache: a new address re-reads and bumps the version", reads == 2 && cache.Version("wb|A") == 1);
            cache.Get("wb|B", "A1", read); cache.Get("wb|C", "A1", read); cache.Get("wb|D", "A1", read);
            cache.Get("wb|A", "A1:B3", read);          // A is the most recently used now; B is the oldest
            cache.Get("wb|E", "A1", read);             // the 5th key evicts B
            reads = 0;
            cache.Get("wb|A", "A1:B3", read); cache.Get("wb|C", "A1", read); cache.Get("wb|D", "A1", read); cache.Get("wb|E", "A1", read);
            Check("SheetCache: the 5th key evicts only the least recently used", reads == 0);
            cache.Get("wb|B", "A1", read);
            Check("SheetCache: the evicted key is read again", reads == 1);
            var c2 = new SheetCache();
            c2.Get("x|1", "A1", read); c2.Get("x|2", "A1", read); c2.Get("y|1", "A1", read);
            reads = 0;
            c2.Drop("x|1");
            Check("SheetCache: Drop bumps the version once", c2.Version("x|1") == 1 && c2.Version("x|2") == 0);
            c2.Get("x|1", "A1", read);
            Check("SheetCache: a dropped key is read again", reads == 1 && c2.Version("x|1") == 1);
            c2.Drop("x|1"); c2.Drop("x|1");
            Check("SheetCache: Version +1 per drop", c2.Version("x|1") == 3);
            c2.Drop("never|seen");
            Check("SheetCache: dropping an unknown key still bumps", c2.Version("never|seen") == 1);
            reads = 0;
            c2.Forget("x|2");
            Check("SheetCache: Forget does not bump the version", c2.Version("x|2") == 0);
            c2.Get("x|2", "A1", read);
            Check("SheetCache: a forgotten key is read again, version still 0", reads == 1 && c2.Version("x|2") == 0);
            c2.DropWorkbook("x");
            Check("SheetCache: DropWorkbook bumps that workbook's keys only", c2.Version("x|1") == 4 && c2.Version("x|2") == 1 && c2.Version("y|1") == 0);
            reads = 0;
            c2.Get("y|1", "A1", read); c2.Get("x|1", "A1", read);
            Check("SheetCache: DropWorkbook keeps other workbooks cached", reads == 1);
            c2.DropWorkbook("xy");
            Check("SheetCache: workbook match is exact (xy does not drop x|...)", c2.Version("x|1") == 4);

            // The report sheet is never data
            Check("ShouldHandle: the report sheet is never data", !Bridge.ShouldHandle("Eşleşmeyenler", null));
            Check("Bridge.ReportSheetName", Bridge.ReportSheetName == "Eşleşmeyenler");

            RunSheetReading();
            RunWriting();
        }

        static Dictionary<string, object> J(params object[] kv)
        {
            var d = new Dictionary<string, object>();
            for (int i = 0; i < kv.Length; i += 2) d[(string)kv[i]] = kv[i + 1];
            return d;
        }

        static object[] A(params object[] items) => items;

        static CellWrite CW(int row, object value) => new CellWrite { Row = row, Value = value };

        // HiddenRows, WriteRuns, the write texts and the page answers (DataPlan.cs): what the fetch and the report write.
        static void RunWriting()
        {
            // HiddenRows: rows 10..1009, hidden: 100..149 and 500
            Func<int, bool> isHidden = r => (r >= 100 && r < 150) || r == 500;
            int reads = 0;
            Func<int, int, bool?> readHidden = (row, rows) =>
            {
                reads++;
                bool first = isHidden(row);
                for (int r = row; r < row + rows; r++) if (isHidden(r) != first) return null;
                return first;
            };
            var hidden = DataPlan.HiddenRows(10, 1000, 256, readHidden);
            Check("HiddenRows: exactly the hidden rows", hidden.Count == 51 && hidden.Contains(100) && hidden.Contains(149)
                && hidden.Contains(500) && !hidden.Contains(99) && !hidden.Contains(150));
            Check("HiddenRows: far fewer reads than rows (" + reads + ")", reads < 60);
            reads = 0;
            var none = DataPlan.HiddenRows(1000, 600, 256, (row, rows) => { reads++; return false; });
            Check("HiddenRows: all visible, one read of the whole span", none.Count == 0 && reads == 1);
            reads = 0;
            var big = DataPlan.HiddenRows(2, 162167, 256, (row, rows) => { reads++; return false; });
            Check("HiddenRows: a 162 000-row sheet without hidden rows costs one read", big.Count == 0 && reads == 1);
            reads = 0;
            var all = DataPlan.HiddenRows(10, 600, 256, (row, rows) => { reads++; return true; });
            Check("HiddenRows: all hidden, one read", all.Count == 600 && all.Contains(10) && all.Contains(609) && reads == 1);
            var stubborn = DataPlan.HiddenRows(1, 3, 256, (row, rows) => null);
            Check("HiddenRows: a single row answering null is visible", stubborn.Count == 0);
            Check("HiddenRows: nothing", DataPlan.HiddenRows(5, 0, 256, (row, rows) => true).Count == 0);

            // WriteRuns
            var runs = DataPlan.WriteRuns(new[] { CW(7, "c"), CW(5, 1.0), CW(6, "b"), CW(9, 2.0), CW(12, "x"), CW(6, "b2") });
            Check("WriteRuns: sorted runs of consecutive rows", runs.Count == 3 && runs[0].FirstRow == 5 && runs[0].Values.Length == 3
                && runs[1].FirstRow == 9 && runs[1].Values.Length == 1 && runs[2].FirstRow == 12);
            Check("WriteRuns: values in row order, the last value of a repeated row wins",
                (double)runs[0].Values[0] == 1.0 && (string)runs[0].Values[1] == "b2" && (string)runs[0].Values[2] == "c");
            Check("WriteRuns: nothing", DataPlan.WriteRuns(new CellWrite[0]).Count == 0);

            // UpdatedRows
            var plan = new WritePlan();
            plan.Columns.Add(new ColumnWrite { Cells = { CW(3, 1.0), CW(4, 2.0) } });
            plan.Columns.Add(new ColumnWrite { Cells = { CW(4, "a"), CW(8, "b") } });
            Check("UpdatedRows: distinct rows over the columns", DataPlan.UpdatedRows(plan) == 3);

            // ExcelText
            Check("ExcelText: plain text unchanged", DataPlan.ExcelText("Montajlı; Sipariş") == "Montajlı; Sipariş");
            Check("ExcelText: key-like text unchanged", DataPlan.ExcelText("12-ABC-003") == "12-ABC-003");
            Check("ExcelText: a formula is kept as text", DataPlan.ExcelText("=HYPERLINK(\"x\")") == "'=HYPERLINK(\"x\")");
            Check("ExcelText: leading + - @", DataPlan.ExcelText("+1") == "'+1" && DataPlan.ExcelText("-x") == "'-x" && DataPlan.ExcelText("@a") == "'@a");
            Check("ExcelText: number- and date-like text", DataPlan.ExcelText("12") == "'12" && DataPlan.ExcelText("1/2") == "'1/2"
                && DataPlan.ExcelText("1.250,5") == "'1.250,5" && DataPlan.ExcelText("(3)") == "'(3)" && DataPlan.ExcelText("12 %") == "'12 %");
            Check("ExcelText: a list with a separator other than the number ones stays", DataPlan.ExcelText("1,5; 2") == "1,5; 2");
            Check("ExcelText: truth values", DataPlan.ExcelText("true") == "'true" && DataPlan.ExcelText("Doğru") == "'Doğru");
            Check("ExcelText: no digit is no number", DataPlan.ExcelText("e") == "e" && DataPlan.ExcelText("") == "");

            // SheetLink
            Check("SheetLink: quoted", DataPlan.SheetLink("Veri 1", 7) == "'Veri 1'!A7");
            Check("SheetLink: apostrophe doubled", DataPlan.SheetLink("Ali'nin", 12) == "'Ali''nin'!A12");

            // WritePrompt / FetchStatus
            Check("WritePrompt: the spec text", DataPlan.WritePrompt(120, 35)
                == "120 hücre yazılacak; 35 dolu hücrenin üzerine yazılacak. Devam edilsin mi?  (Bu işlem Ctrl+Z ile geri alınamaz.)");
            Check("FetchStatus: updated only", DataPlan.FetchStatus(4, 0, 0) == "4 satır güncellendi");
            Check("FetchStatus: with unmatched and skipped",
                DataPlan.FetchStatus(4, 2, 3) == "4 satır güncellendi, 2 satır modelde bulunamadı, 3 bileşende sayı yoktu");
            Check("FetchStatus: skipped only", DataPlan.FetchStatus(1, 0, 3) == "1 satır güncellendi, 3 bileşende sayı yoktu");

            // ParseAttributes: as JavaScriptSerializer gives it (int, decimal, object[], dictionaries)
            var attrs = DataPlan.ParseAttributes(J(
                "type", "attributes",
                "columns", A(J("name", "WEIGHT", "mode", "sum"), J("name", "Status", "mode", "list")),
                "rows", A(J("row", 5, "values", A(12.5m, "Montajlı")), J("row", 6, "values", A(3, null)), J("values", A(1)),
                    J("row", 7.5m, "values", A(1)), J("row", 8, "values", A(true, J("x", 1)))),
                "skipped", 3,
                "unmatchedRows", A(9, 10, "x")));
            Check("ParseAttributes: names", attrs.Names.SequenceEqual(new[] { "WEIGHT", "Status" }));
            Check("ParseAttributes: rows with a whole row number only", attrs.Rows.Count == 3 && attrs.Rows[0].Row == 5
                && attrs.Rows[1].Row == 6 && attrs.Rows[2].Row == 8);
            Check("ParseAttributes: numbers become double, text stays, null stays",
                (double)attrs.Rows[0].Values[0] == 12.5 && (string)attrs.Rows[0].Values[1] == "Montajlı"
                && (double)attrs.Rows[1].Values[0] == 3.0 && attrs.Rows[1].Values[1] == null);
            Check("ParseAttributes: true is text, an object is nothing", (string)attrs.Rows[2].Values[0] == "true" && attrs.Rows[2].Values[1] == null);
            Check("ParseAttributes: skipped and unmatched rows", attrs.Skipped == 3 && attrs.UnmatchedRows.SequenceEqual(new[] { 9, 10 }));
            var empty = DataPlan.ParseAttributes(J("type", "attributes", "columns", A(), "rows", A(), "skipped", 0, "unmatchedRows", A(4)));
            Check("ParseAttributes: nothing matched", empty.Names.Count == 0 && empty.Rows.Count == 0 && empty.UnmatchedRows.SequenceEqual(new[] { 4 }));
            Check("ParseAttributes: null message", DataPlan.ParseAttributes(null).Rows.Count == 0);
            var planned = DataPlan.PlanWrite(new[] { R("UID", "WEIGHT"), R("u1", 1.0) }, 4, Keys, attrs.Names, attrs.Rows);
            Check("ParseAttributes + PlanWrite: rows 5, 6 and 8 into WEIGHT, Status a new column",
                planned.Columns.Count == 2 && planned.Columns[0].Column == 1 && planned.Columns[0].Cells.Count == 3
                && planned.Columns[1].IsNew && planned.Columns[1].Column == 2 && planned.Overwrites == 1);

            // ParseChecked
            var checkedAnswer = DataPlan.ParseChecked(J(
                "type", "checked", "total", 120,
                "rows", A(J("row", 9, "missing", A(J("attr", "UID", "value", "u9"))),
                    J("row", 4, "missing", A(J("attr", "ISOKEY-Unique", "value", "12-ABC-003"), J("attr", "UID", "value", 7))),
                    J("missing", A()))));
            Check("ParseChecked: total, rows in sheet order", checkedAnswer.Total == 120 && checkedAnswer.Rows.Count == 2
                && checkedAnswer.Rows[0].Row == 4 && checkedAnswer.Rows[1].Row == 9);
            Check("ParseChecked: missing pairs, numbers as text", checkedAnswer.Rows[0].Missing.Count == 2
                && checkedAnswer.Rows[0].Missing[0].Key == "ISOKEY-Unique" && checkedAnswer.Rows[0].Missing[0].Value == "12-ABC-003"
                && checkedAnswer.Rows[0].Missing[1].Value == "7");
            Check("ParseChecked: nothing unmatched", DataPlan.ParseChecked(J("type", "checked", "total", 3, "rows", A())).Rows.Count == 0);

            RunFormulaGuard();
        }

        // GuardFormulas (ruling R9), the Text-format rule (R10) and the cell readers they rely on.
        static void RunFormulaGuard()
        {
            // PlanWrite marks the cells that are filled now
            var used = new[] { R("UID", "WEIGHT"), R("u1", 5.0), R("u2", ""), R("u3", "") };
            var plan = DataPlan.PlanWrite(used, 1, Keys, new[] { "WEIGHT", "Yeni" },
                new[] { F(2, 6.0, "a"), F(3, 7.0, null), F(4, 8.0, null), F(5, 9.0, null) });
            var weight = Col(plan, "WEIGHT");
            Check("PlanWrite: Filled follows the cached value", weight.Cells.Count == 4 && weight.Cells[0].Filled
                && !weight.Cells[1].Filled && !weight.Cells[2].Filled && !weight.Cells[3].Filled && plan.Overwrites == 1);

            // row 3 holds =IFERROR(...,"") (reads as ""), row 4 holds #N/A without a formula; column 2 is the new one
            var states = new Dictionary<long, CellState> {
                { 3, new CellState { Formula = true } },
                { 4, new CellState { Error = true } } };
            Func<int, int, CellState> state = (column, row) =>
            {
                CellState st;
                return column == 1 && states.TryGetValue(row, out st) ? st : default(CellState);
            };
            var guarded = DataPlan.GuardFormulas(plan, state);
            var gw = Col(guarded, "WEIGHT");
            Check("GuardFormulas: the formula cell is left out and counted", guarded.FormulaSkipped == 1
                && gw.Cells.Count == 3 && gw.Cells.All(c => c.Row != 3));
            Check("GuardFormulas: an error cell is filled, so an overwrite", gw.Cells.Single(c => c.Row == 4).Filled
                && guarded.Overwrites == 2 && guarded.Cells == 4);
            Check("GuardFormulas: other columns unchanged", Col(guarded, "Yeni") != null && Col(guarded, "Yeni").IsNew
                && Col(guarded, "Yeni").Cells.Count == 1 && Col(guarded, "Yeni").Column == 2);
            var formulaColumn = DataPlan.GuardFormulas(plan, (column, row) => new CellState { Formula = column == 1 });
            Check("GuardFormulas: a column of formulas is dropped", formulaColumn.Columns.Count == 1
                && formulaColumn.Columns[0].Header == "Yeni" && formulaColumn.FormulaSkipped == 4 && formulaColumn.Cells == 1
                && formulaColumn.Overwrites == 0);
            var all = DataPlan.GuardFormulas(plan, (column, row) => new CellState { Formula = true });
            Check("GuardFormulas: nothing left", all.Cells == 0 && all.Columns.Count == 0 && all.FormulaSkipped == 5);
            Check("GuardFormulas: no formulas, no change", DataPlan.GuardFormulas(plan, (c, r) => default(CellState)).Cells == plan.Cells
                && DataPlan.GuardFormulas(plan, (c, r) => default(CellState)).Overwrites == plan.Overwrites);

            // a stale cache: row 3 reads "" in UsedValues but holds "x" now (typed with EnableEvents off, or a sheet swap)
            var live = DataPlan.GuardFormulas(plan, (column, row) =>
                DataPlan.LiveState(false, column == 1 && row == 3 ? (object)"x" : null));
            Check("GuardFormulas: cached empty, live value is an overwrite", Col(live, "WEIGHT").Cells.Single(c => c.Row == 3).Filled
                && live.Overwrites == plan.Overwrites + 1 && live.Cells == plan.Cells);
            Check("LiveState: empty, text, number, error", !DataPlan.LiveState(false, null).Filled && !DataPlan.LiveState(false, "").Filled
                && DataPlan.LiveState(false, "x").Filled && !DataPlan.LiveState(false, "x").Error && DataPlan.LiveState(false, 0.0).Filled
                && DataPlan.LiveState(false, -2146826246).Error && DataPlan.LiveState(false, -2146826246).Filled
                && DataPlan.LiveState(true, null).Formula);

            // the prompt and the status name the formula cells
            Check("WritePrompt: with formula cells", DataPlan.WritePrompt(120, 35, 3)
                == "120 hücre yazılacak; 35 dolu hücrenin üzerine yazılacak; 3 formüllü hücre atlandı. Devam edilsin mi?  (Bu işlem Ctrl+Z ile geri alınamaz.)");
            Check("WritePrompt: no formula cells is the spec text", DataPlan.WritePrompt(1, 0, 0)
                == "1 hücre yazılacak; 0 dolu hücrenin üzerine yazılacak. Devam edilsin mi?  (Bu işlem Ctrl+Z ile geri alınamaz.)");
            Check("FetchStatus: with formula cells", DataPlan.FetchStatus(4, 0, 0, 2) == "4 satır güncellendi, 2 formüllü hücre atlandı");

            // ColumnCells / IsFormula
            var grid = (object[,])System.Array.CreateInstance(typeof(object), new[] { 3, 1 }, new[] { 1, 1 });
            grid[1, 1] = "=A1"; grid[2, 1] = 5.0; grid[3, 1] = -2146826246;
            var cells = DataPlan.ColumnCells(grid, 3);
            Check("ColumnCells: a 1-based grid", cells.Length == 3 && (string)cells[0] == "=A1" && (double)cells[1] == 5.0 && cells[2] is int);
            Check("ColumnCells: a single cell answers a scalar", DataPlan.ColumnCells("x", 1).Length == 1 && (string)DataPlan.ColumnCells("x", 1)[0] == "x");
            Check("IsFormula", DataPlan.IsFormula("=SUM(A1)") && !DataPlan.IsFormula("12") && !DataPlan.IsFormula(5.0) && !DataPlan.IsFormula(null)
                && !DataPlan.IsFormula(""));

            // Text format (R10)
            Check("IsTextFormat: @ only", DataPlan.IsTextFormat("@") && !DataPlan.IsTextFormat("General") && !DataPlan.IsTextFormat(null)
                && !DataPlan.IsTextFormat(DBNull.Value));
            Check("TextFor: a Text-formatted block gets no apostrophe", DataPlan.TextFor("12", true) == "12" && DataPlan.TextFor("=x", true) == "=x");
            Check("TextFor: other or mixed formats keep the prefix", DataPlan.TextFor("12", false) == "'12" && DataPlan.TextFor("abc", false) == "abc");
        }

        static RowSpan RS(int first, int count) => new RowSpan { First = first, Count = count };

        static bool Same(List<RowSpan> actual, params RowSpan[] expected) =>
            actual.Count == expected.Length && actual.Zip(expected, (a, e) => a.First == e.First && a.Count == e.Count).All(x => x);

        // What a selection sends as "show" (DataPlan.cs): no whole columns, no rows hidden by a filter, every area counts.
        static void RunShowSelection()
        {
            // IsWholeColumnSelection: sheetRows is Worksheet.Rows.Count
            Check("IsWholeColumnSelection: a whole column", DataPlan.IsWholeColumnSelection(1048576, 1048576));
            Check("IsWholeColumnSelection: a whole column of an .xls sheet", DataPlan.IsWholeColumnSelection(65536, 65536));
            Check("IsWholeColumnSelection: one row short is not", !DataPlan.IsWholeColumnSelection(1048575, 1048576));
            Check("IsWholeColumnSelection: a cell or a whole row is not", !DataPlan.IsWholeColumnSelection(1, 1048576));
            Check("IsWholeColumnSelection: nothing is not", !DataPlan.IsWholeColumnSelection(0, 0));

            // RowRuns: rows -> runs of consecutive rows, ascending
            Check("RowRuns: runs of consecutive rows", Same(DataPlan.RowRuns(new[] { 5, 6, 7, 9, 10, 12 }), RS(5, 3), RS(9, 2), RS(12, 1)));
            Check("RowRuns: unsorted rows and repeats", Same(DataPlan.RowRuns(new[] { 7, 5, 6, 6 }), RS(5, 3)));
            Check("RowRuns: nothing", DataPlan.RowRuns(new int[0]).Count == 0);

            // Hull: the span covering every span (the columns of all areas)
            var hull = DataPlan.Hull(new[] { RS(10, 1), RS(3, 2) });
            Check("Hull: from the first start to the last end", hull.HasValue && hull.Value.First == 3 && hull.Value.Count == 8);
            var inner = DataPlan.Hull(new[] { RS(2, 10), RS(4, 2) });
            Check("Hull: a span inside another", inner.HasValue && inner.Value.First == 2 && inner.Value.Count == 10);
            Check("Hull: nothing gives null", DataPlan.Hull(new RowSpan[0]) == null);

            // FirstSelectedRows: no filter -> no reads, the first `want` data rows
            int reads = 0;
            var plain = DataPlan.FirstSelectedRows(new[] { RS(1, 1048576) }, 1, 10000, 501, 256, null);
            Check("FirstSelectedRows: no filter, the first rows below the header", plain.Count == 501 && plain[0] == 2 && plain[500] == 502);
            // a filter hides every even row of 2..100000: only the rows needed are read, not the whole selection
            Func<int, int, bool?> evenHidden = (row, rows) =>
            {
                reads++;
                if (rows == 1) return row % 2 == 0;
                return null;
            };
            var odd = DataPlan.FirstSelectedRows(new[] { RS(2, 99999) }, 1, 100000, 501, 256, evenHidden);
            Check("FirstSelectedRows: hidden rows left out", odd.Count == 501 && odd[0] == 3 && odd[500] == 1003 && odd.All(r => r % 2 == 1));
            Check("FirstSelectedRows: stops reading once enough rows are found (" + reads + " reads)", reads > 0 && reads < 4000);
            // every area counts, in sheet order, hidden rows of any area left out
            var hidden21 = new HashSet<int> { 21 };
            Func<int, int, bool?> read21 = (row, rows) =>
            {
                int n = Enumerable.Range(row, rows).Count(hidden21.Contains);
                return n == 0 ? false : n == rows ? true : (bool?)null;
            };
            var areas = DataPlan.FirstSelectedRows(new[] { RS(20, 3), RS(5, 2) }, 1, 100, 501, 256, read21);
            Check("FirstSelectedRows: all areas, ascending, without hidden 21", Same(areas, 5, 6, 20, 22));
            var cut = DataPlan.FirstSelectedRows(new[] { RS(1, 4), RS(8, 50) }, 3, 10, 501, 256, read21);
            Check("FirstSelectedRows: cut below the header and at the last row", Same(cut, 4, 8, 9, 10));
            var few = DataPlan.FirstSelectedRows(new[] { RS(5, 2), RS(20, 3) }, 1, 100, 3, 256, read21);
            Check("FirstSelectedRows: at most `want` rows", Same(few, 5, 6, 20));
            var allHidden = DataPlan.FirstSelectedRows(new[] { RS(21, 1) }, 1, 100, 501, 256, read21);
            Check("FirstSelectedRows: only hidden rows gives nothing", allHidden.Count == 0);
        }

        // Seçilenleri renklendir / Tümünü renklendir (DataPlan.cs): the selected columns are the criterion, only visible rows,
        // the colour of each sent row from its own Color cell.
        static void RunColorScope()
        {
            var keys = new[] { "Pipeline Reference", "Unique Spool", "UID" };
            // the used range starts in column C (3): C Pipeline Reference, D Color, E Unique Spool, F Note, G UID, H uid (a repeat)
            var header = R("Pipeline Reference", "Color", "Unique Spool", " Note ", "UID", "uid");
            var spool = DataPlan.SelectedKeyColumns(header, 3, new[] { RS(5, 1) }, keys);
            Check("SelectedKeyColumns: cells in Unique Spool give only that key", spool.Columns.SequenceEqual(new[] { 2 })
                && spool.Keys.SequenceEqual(new[] { "Unique Spool" }) && spool.Headers.SequenceEqual(new[] { "Unique Spool" }));
            var ctrl = DataPlan.SelectedKeyColumns(header, 3, new[] { RS(7, 1), RS(3, 1) }, keys);
            Check("SelectedKeyColumns: every Ctrl area counts, the columns between them do not", ctrl.Columns.SequenceEqual(new[] { 0, 4 })
                && ctrl.Keys.SequenceEqual(new[] { "Pipeline Reference", "UID" }));
            var span = DataPlan.SelectedKeyColumns(header, 3, new[] { RS(4, 3) }, keys);
            Check("SelectedKeyColumns: a block over Color..Note keeps the key among them", span.Columns.SequenceEqual(new[] { 2 })
                && span.Headers.SequenceEqual(new[] { "Color", "Unique Spool", "Note" }));
            var note = DataPlan.SelectedKeyColumns(header, 3, new[] { RS(6, 1), RS(4, 1) }, keys);
            Check("SelectedKeyColumns: no key header selected", note.Columns.Count == 0 && note.Keys.Count == 0
                && note.Headers.SequenceEqual(new[] { "Color", "Note" }));
            var row = DataPlan.SelectedKeyColumns(header, 3, new[] { RS(1, 16384) }, keys);
            Check("SelectedKeyColumns: a whole row keeps every key column, a repeated key once", row.Columns.SequenceEqual(new[] { 0, 2, 4 })
                && row.Keys.SequenceEqual(new[] { "Pipeline Reference", "Unique Spool", "UID" }));
            var dup = DataPlan.SelectedKeyColumns(header, 3, new[] { RS(8, 1) }, keys);
            Check("SelectedKeyColumns: the repeated key column itself when only it is selected", dup.Columns.SequenceEqual(new[] { 5 })
                && dup.Keys.SequenceEqual(new[] { "UID" }));
            var outside = DataPlan.SelectedKeyColumns(header, 3, new[] { RS(20, 2), RS(1, 2) }, keys);
            Check("SelectedKeyColumns: columns outside the used range", outside.Columns.Count == 0 && outside.Headers.Count == 0);

            Check("NotKeyColumnStatus: the selected header", DataPlan.NotKeyColumnStatus(new[] { "Note" })
                == "Seçili sütun bir anahtar sütun değil: Note");
            Check("NotKeyColumnStatus: short, at most three headers", DataPlan.NotKeyColumnStatus(new[] { "A", "B", "C", "D", "E" })
                == "Seçili sütun bir anahtar sütun değil: A, B, C, …");
            Check("NotKeyColumnStatus: no header", DataPlan.NotKeyColumnStatus(new string[0])
                == "Seçili sütun bir anahtar sütun değil: (başlık yok)");

            // KeyedRows limited to the selected key columns: values[0] is the header on sheet row 1
            var values = new[] {
                header,
                R("L1", "", "S-1", "x", "u1", ""),
                R("L2", "", "", "y", "u2", ""),
                R("L3", "", 7.0, "", "", "u3") };
            var bySpool = DataPlan.KeyedRows(values, 1, keys, spool.Columns);
            Check("KeyedRows(columns): only the selected key, rows without it skipped", bySpool.Count == 2
                && bySpool[0].Row == 2 && bySpool[0].Keys.Count == 1 && bySpool[0].Keys["Unique Spool"] == "S-1"
                && bySpool[1].Row == 4 && bySpool[1].Keys["Unique Spool"] == "7");
            var byDup = DataPlan.KeyedRows(values, 1, keys, dup.Columns);
            Check("KeyedRows(columns): the repeated column read when it is the one selected", byDup.Count == 1 && byDup[0].Row == 4
                && byDup[0].Keys["UID"] == "u3");
            Check("KeyedRows(columns): null keeps every key column", DataPlan.KeyedRows(values, 1, keys, null).Count == 3
                && DataPlan.KeyedRows(values, 1, keys, null)[0].Keys.Count == 3);
            Check("KeyedRows(columns): no key column selected gives nothing", DataPlan.KeyedRows(values, 1, keys, new int[0]).Count == 0);

            // ColorAreas: Seçilenleri -> the selection's rows; Tümünü -> every data row below the header
            Check("ColorAreas: selected rows as they are", Same(DataPlan.ColorAreas(true, new[] { RS(5, 2), RS(9, 1) }, 1, 100), RS(5, 2), RS(9, 1)));
            Check("ColorAreas: the whole sheet below the header", Same(DataPlan.ColorAreas(false, new[] { RS(5, 2) }, 3, 100), RS(4, 97)));
            Check("ColorAreas: a sheet with only the header", DataPlan.ColorAreas(false, new[] { RS(5, 2) }, 3, 3).Count == 0);
            // Tümünü on a filtered sheet: only the visible rows
            var visible = DataPlan.SelectedRows(DataPlan.ColorAreas(false, new[] { RS(7, 1) }, 1, 8), new HashSet<int> { 3, 4, 7 }, 1, 8);
            Check("ColorAreas + SelectedRows: Tümünü leaves out the rows a filter hides", Same(visible, 2, 5, 6, 8));

            // FillRuns: runs of the rows to colour, each cut to its first and last keyed row
            var runs = DataPlan.FillRuns(new[] { 2, 3, 4, 5, 6, 7, 8, 9, 10, 15, 16, 17, 30, 31 }, new[] { 3, 5, 9, 16 });
            Check("FillRuns: cut to the keyed rows, a run without one dropped", Same(runs, RS(3, 7), RS(16, 1)));
            Check("FillRuns: nothing keyed", DataPlan.FillRuns(new[] { 2, 3 }, new int[0]).Count == 0);

            // FillsOfRuns: only the cells of the runs are read
            var readRows = new HashSet<int>();
            Func<int, int?> fillOf = r => r == 5 ? (int?)0x0000FF : null;   // only row 5 is filled
            var fills = DataPlan.FillsOfRuns(new[] { RS(3, 7), RS(16, 1) }, 256, (first, count) =>
            {
                for (int r = first; r < first + count; r++) readRows.Add(r);
                for (int r = first; r < first + count; r++) if (fillOf(r) != fillOf(first)) return new BlockFill { Mixed = true };
                return new BlockFill { Color = fillOf(first) };
            });
            Check("FillsOfRuns: reads only the runs' cells", readRows.SetEquals(new[] { 3, 4, 5, 6, 7, 8, 9, 16 }));
            Check("FillsOfRuns: a fill per row of the runs", fills.Count == 8 && fills[5] == 0x0000FF && fills[3] == null && fills[16] == null);

            // ColorRows: the colour and the text of each row's own Color cell, the keys as sent
            var colorRows = DataPlan.ColorRows(values, 1, 1, bySpool, new Dictionary<int, int?> { { 2, 0x00B050 }, { 4, null } });
            Check("ColorRows: colour, Color text and keys of each row", colorRows.Count == 2 && colorRows[0].Row == 2
                && colorRows[0].Color == "#50b000" && colorRows[1].Color == "#ffffff" && colorRows[0].Text == ""
                && colorRows[0].Keys.Count == 1 && colorRows[0].Keys["Unique Spool"] == "S-1");

            var spoolKey = new[] { "Unique Spool" };
            Check("NoColorRowsStatus: Seçilenleri, no row of the sheet has the key", DataPlan.NoColorRowsStatus(true, false, spoolKey)
                == "Seçili satırlarda Unique Spool değeri yok");
            Check("NoColorRowsStatus: Tümünü, no row of the sheet has the key", DataPlan.NoColorRowsStatus(false, false, spoolKey)
                == "Unique Spool değeri olan satır yok");
            Check("NoColorRowsStatus: Seçilenleri, keyed rows only hidden or outside the selection",
                DataPlan.NoColorRowsStatus(true, true, spoolKey) == "Seçili görünür satırlarda Unique Spool değeri yok");
            Check("NoColorRowsStatus: Tümünü, keyed rows only hidden by the filter",
                DataPlan.NoColorRowsStatus(false, true, new[] { "Pipeline Reference", "UID" }) == "Görünen satırlarda Pipeline Reference, UID değeri yok");

            Check("ColorizeStatus: rows, colours and the criterion", DataPlan.ColorizeStatus(139, 3, new[] { "Unique Spool" })
                == "139 satır, 3 renk gönderildi (ölçüt: Unique Spool)");
        }

        // A 162 168-row sheet (1.2.3): Seçilenleri renklendir and Modelden getir read the header and the selected rows only,
        // Tümünü renklendir the criterion and Color columns only; the 50 000 limit counts the rows sent, not the sheet.
        static void RunLargeSheet()
        {
            // ReadBlocks: runs of consecutive rows, runs at most maxGap rows apart joined into one block
            Check("ReadBlocks: maxGap 0 is RowRuns", Same(DataPlan.ReadBlocks(new[] { 5, 6, 7, 9, 10, 12 }, 0), RS(5, 3), RS(9, 2), RS(12, 1)));
            Check("ReadBlocks: a gap of one row is read across", Same(DataPlan.ReadBlocks(new[] { 5, 6, 7, 9, 10, 300, 301 }, 1), RS(5, 6), RS(300, 2)));
            Check("ReadBlocks: unsorted rows and repeats", Same(DataPlan.ReadBlocks(new[] { 10, 5, 6, 5, 8 }, 2), RS(5, 6)));
            Check("ReadBlocks: nothing", DataPlan.ReadBlocks(new int[0], 256).Count == 0);
            var every300 = DataPlan.ReadBlocks(Enumerable.Range(0, 10).Select(i => 2 + i * 300), 256);
            Check("ReadBlocks: rows further apart than maxGap stay separate blocks", every300.Count == 10 && every300.All(b => b.Count == 1));
            var allRows = DataPlan.ReadBlocks(Enumerable.Range(2, 162168), 256);
            Check("ReadBlocks: every data row of a 162 168-row sheet is one block", Same(allRows, RS(2, 162168)));

            // SparseValues: header on sheet row 3, the cells of a fake sheet: "r{row}c{column index}"
            var header = R("Pipeline Reference", "Color", "Unique Spool", "UID", "Note", "WEIGHT");
            var calls = new List<int[]>();
            Func<int, int, int, int, object[][]> read = (row, rows, column, columns) =>
            {
                calls.Add(new[] { row, rows, column, columns });
                return Enumerable.Range(row, rows).Select(r => Enumerable.Range(column, columns).Select(c => (object)("r" + r + "c" + c)).ToArray()).ToArray();
            };
            var sparse = DataPlan.SparseValues(header, 3, new[] { RS(5, 2), RS(9, 1) }, new[] { RS(0, 1), RS(2, 2) }, read);
            Check("SparseValues: one read per block and column run", calls.Count == 4
                && calls.Any(c => c.SequenceEqual(new[] { 5, 2, 0, 1 })) && calls.Any(c => c.SequenceEqual(new[] { 5, 2, 2, 2 }))
                && calls.Any(c => c.SequenceEqual(new[] { 9, 1, 0, 1 })) && calls.Any(c => c.SequenceEqual(new[] { 9, 1, 2, 2 })));
            Check("SparseValues: values[0] is the header, up to the last row read", sparse.Length == 7 && ReferenceEquals(sparse[0], header));
            Check("SparseValues: rows not read are null", sparse[1] == null && sparse[4] == null && sparse[5] == null);
            Check("SparseValues: a read row holds the cells read, up to the last column read", sparse[2].Length == 4
                && (string)sparse[2][0] == "r5c0" && sparse[2][1] == null && (string)sparse[2][2] == "r5c2" && (string)sparse[2][3] == "r5c3"
                && (string)sparse[3][3] == "r6c3" && (string)sparse[6][0] == "r9c0");
            calls.Clear();
            var clipped = DataPlan.SparseValues(header, 3, new[] { RS(1, 4) }, new[] { RS(5, 4) }, read);
            Check("SparseValues: the header and the rows above it are never read, columns cut to the header",
                ReferenceEquals(clipped[0], header) && clipped.Length == 2 && calls.Count == 1 && calls[0].SequenceEqual(new[] { 4, 1, 5, 1 })
                && (string)clipped[1][5] == "r4c5");
            calls.Clear();
            var none = DataPlan.SparseValues(header, 3, new RowSpan[0], new[] { RS(0, 1) }, read);
            Check("SparseValues: no rows, no reads", none.Length == 1 && calls.Count == 0);
            Check("SparseValues: no columns, no reads", DataPlan.SparseValues(header, 3, new[] { RS(5, 2) }, new RowSpan[0], read).Length >= 1 && calls.Count == 0);
            // empty cells (null, "") and gap rows allocate no row; a value in any column run does
            Func<int, int, int, int, object[][]> mostlyEmpty = (row, rows, column, columns) =>
                Enumerable.Range(row, rows).Select(r => Enumerable.Range(column, columns)
                    .Select(c => r == 7 && c == 3 ? (object)"S-7" : r == 6 ? "" : null).ToArray()).ToArray();
            var empties = DataPlan.SparseValues(header, 3, new[] { RS(4, 5) }, new[] { RS(0, 1), RS(3, 1) }, mostlyEmpty);
            Check("SparseValues: empty rows stay null, a row with a value is allocated", empties.Length == 6
                && empties[1] == null && empties[2] == null && empties[3] == null && empties[5] == null
                && empties[4] != null && empties[4].Length == 4 && empties[4][0] == null && (string)empties[4][3] == "S-7");
            var emptyKeyed = DataPlan.KeyedRows(empties, 3, new[] { "UID" }, null, new[] { 0, 3 });
            Check("SparseValues + KeyedRows: null rows read as empty", emptyKeyed.Count == 1 && emptyKeyed[0].Row == 7
                && emptyKeyed[0].Keys["UID"] == "S-7");

            // The same rows and keys as from the whole used range, and the Color cell text of ColorRows
            var keys = new[] { "Pipeline Reference", "Unique Spool", "UID" };
            var full = new List<object[]> { header };
            for (int r = 4; r <= 40; r++)
                full.Add(r == 20 ? header.ToArray()                                             // a repeat of the header row
                    : R(r % 3 == 0 ? "L" + r : "", r % 5 == 0 ? "" : "Montajlı", r % 4 == 0 ? (object)(double)r : "S-" + r, r % 7 == 0 ? "u" + r : null, "n", 1.0));
            var fullValues = full.ToArray();
            Func<int, int, int, int, object[][]> fromFull = (row, rows, column, columns) =>
                Enumerable.Range(row, rows).Select(r => fullValues[r - 3].Skip(column).Take(columns).ToArray()).ToArray();
            var keyCols = new[] { 0, 2, 3 };
            var allData = DataPlan.SparseValues(header, 3, DataPlan.ReadBlocks(Enumerable.Range(4, 37), 256), DataPlan.RowRuns(keyCols), fromFull);
            var expected = DataPlan.KeyedRows(fullValues, 3, keys);
            var actual = DataPlan.KeyedRows(allData, 3, keys, null, keyCols);
            Check("KeyedRows(readColumns): the same rows and keys as from the whole used range, header repeat skipped",
                expected.Count == actual.Count && expected.Count > 0 && expected.All(k => k.Row != 20)
                && expected.Zip(actual, (e, a) => e.Row == a.Row && e.Keys.Count == a.Keys.Count && e.Keys.All(kv => a.Keys[kv.Key] == kv.Value)).All(x => x));
            var spool = DataPlan.SelectedKeyColumns(header, 1, new[] { RS(3, 1) }, keys);
            var colorRead = DataPlan.SparseValues(header, 3, new[] { RS(4, 37) }, DataPlan.RowRuns(new[] { 2, 1 }), fromFull);
            var keyedSpool = DataPlan.KeyedRows(colorRead, 3, keys, spool.Columns, new[] { 2, 1 });
            var fullSpool = DataPlan.KeyedRows(fullValues, 3, keys, spool.Columns);
            var colorText = DataPlan.ColorRows(colorRead, 3, 1, keyedSpool, null);
            var colorFull = DataPlan.ColorRows(fullValues, 3, 1, fullSpool, null);
            Check("ColorRows: the Color text from the columns read equals the whole-sheet text", colorText.Count == colorFull.Count
                && colorText.Count > 0 && colorText.Zip(colorFull, (a, e) => a.Row == e.Row && a.Text == e.Text).All(x => x));
            var repeatInRead = new[] { header, R("Pipeline Reference", null, "Unique Spool"), R("x", null, "Unique Spool") };
            var repeatKeyed = DataPlan.KeyedRows(repeatInRead, 1, keys, null, new[] { 0, 2 });
            Check("KeyedRows(readColumns): a row equal to the header in the columns read is a header repeat",
                repeatKeyed.Count == 1 && repeatKeyed[0].Row == 3);

            // The reported case: 8 Unique Spool cells selected on a sheet with 162 168 used rows
            int cellsRead = 0;
            Func<int, int, int, int, object[][]> big = (row, rows, column, columns) =>
            {
                cellsRead += rows * columns;
                return Enumerable.Range(row, rows).Select(r => Enumerable.Range(column, columns)
                    .Select(c => c == 2 ? (object)("S-" + r) : c == 1 ? "Montajlı" : null).ToArray()).ToArray();
            };
            int lastRow = 162168;
            var selected = DataPlan.SelectedRows(new[] { RS(1000, 8) }, null, 1, lastRow);
            var bigRead = DataPlan.SparseValues(header, 1, DataPlan.ReadBlocks(selected, 256), DataPlan.RowRuns(new[] { 2, 1 }), big);
            var bigKeyed = DataPlan.KeyedRows(bigRead, 1, keys, spool.Columns, new[] { 2, 1 });
            Check("Large sheet: 8 selected rows read 8 x 2 cells and send 8 rows", cellsRead == 16 && bigKeyed.Count == 8
                && bigKeyed[0].Row == 1000 && bigKeyed[7].Row == 1007);
            Check("Large sheet: 8 rows are within the limit", DataPlan.SentRowsLimit(bigKeyed.Count, 50000, true) == null);

            // Tümünü on the same sheet: the criterion and Color columns of every data row, quickly
            cellsRead = 0;
            var watch = Stopwatch.StartNew();
            var everyRow = DataPlan.SelectedRows(DataPlan.ColorAreas(false, new[] { RS(1, 1) }, 1, lastRow), null, 1, lastRow);
            var columnsRead = DataPlan.SparseValues(header, 1, DataPlan.ReadBlocks(everyRow, 256), DataPlan.RowRuns(new[] { 2, 1 }), big);
            var everyKeyed = DataPlan.KeyedRows(columnsRead, 1, keys, spool.Columns, new[] { 2, 1 });
            Check("Large sheet: Tümünü reads only the columns asked for", cellsRead == 2 * 162167 && everyKeyed.Count == 162167
                && columnsRead.Length == 162168 && columnsRead[1].Length == 3 && columnsRead[1][0] == null);
            Check("Large sheet: Tümünü above the limit names the rows and the filter",
                DataPlan.SentRowsLimit(everyKeyed.Count, 50000, false) == "Gönderilecek satır çok fazla (162167); en çok 50000 — filtreyle daraltın.");
            Check("Large sheet: Tümünü planning of 162 167 rows under 3 s (took " + watch.ElapsedMilliseconds + " ms)", watch.ElapsedMilliseconds < 3000);

            // SentRowsLimit: the rows that will be sent, at most max
            Check("SentRowsLimit: at the limit is fine", DataPlan.SentRowsLimit(50000, 50000, true) == null && DataPlan.SentRowsLimit(0, 50000, false) == null);
            Check("SentRowsLimit: a selection above the limit", DataPlan.SentRowsLimit(50001, 50000, true)
                == "Gönderilecek satır çok fazla (50001); en çok 50000 — seçimi daraltın.");

            // WriteColumns: the existing columns PlanWrite writes into (first column of a header, never a key, no new ones)
            var used = new[] {
                R("Pipeline Reference", "WEIGHT", "Not", "WEIGHT"),
                R("L1", 5.0, "x", null),
                R("L2", null, null, null),
                R("L3", 7.0, "", null) };
            var names = new[] { "Not", "Weight", "Pipeline-Reference", "Ağırlık", "weight" };
            Check("WriteColumns: existing, non-key columns, ascending", DataPlan.WriteColumns(used[0], new[] { "Pipeline Reference" }, names)
                .SequenceEqual(new[] { 1, 2 }));
            Check("WriteColumns: nothing existing", DataPlan.WriteColumns(used[0], new string[0], new[] { "Yeni" }).Count == 0);
            // PlanWrite on the header and the answered rows' cells of those columns equals PlanWrite on the whole used range
            var answered = new[] { F(11, "x", 5.0 + 1e-12, "L", 2.5, 1.0), F(12, "k", 3.0, null, null, null), F(13, "q", 9.0, "z", 1.0, 2.0) };
            Func<int, int, int, int, object[][]> fromUsed = (row, rows, column, columns) =>
                Enumerable.Range(row, rows).Select(r => used[r - 10].Skip(column).Take(columns).ToArray()).ToArray();
            var targets = DataPlan.WriteColumns(used[0], new[] { "Pipeline Reference" }, names);
            var rowsRead = DataPlan.SparseValues(used[0], 10, DataPlan.ReadBlocks(answered.Select(a => a.Row), 256), DataPlan.RowRuns(targets), fromUsed);
            var fromSparse = DataPlan.PlanWrite(rowsRead, 10, new[] { "Pipeline Reference" }, names, answered);
            var fromWhole = DataPlan.PlanWrite(used, 10, new[] { "Pipeline Reference" }, names, answered);
            Check("PlanWrite: the rows read give the whole-sheet plan", SamePlan(fromSparse, fromWhole) && fromWhole.Cells > 0
                && fromWhole.Columns.Any(c => c.IsNew && c.Column == 4) && fromWhole.Overwrites > 0);
        }

        static bool SamePlan(WritePlan a, WritePlan b) =>
            a.Cells == b.Cells && a.Overwrites == b.Overwrites && a.Columns.Count == b.Columns.Count
            && a.Columns.Zip(b.Columns, (x, y) => x.Column == y.Column && x.Header == y.Header && x.IsNew == y.IsNew
                && x.Cells.Count == y.Cells.Count
                && x.Cells.Zip(y.Cells, (p, q) => p.Row == q.Row && p.Filled == q.Filled && Equals(p.Value, q.Value)).All(t => t)).All(t => t);

        // KeyedRows, FillsByBlocks and CheckHeader (DataPlan.cs): what the add-in reads from a data sheet.
        static void RunSheetReading()
        {
            // KeyedRows: values[0] is the header on sheet row 3
            var values = new[] {
                R("UID", "Color", "pipeline-reference", "UID"),
                R("u1", "x", "", "dup"),
                R("", "y", null, "only the 2nd UID column"),
                R("UID", "Color", "pipeline-reference", "UID"),
                R(42.0, null, "L1", null) };
            var keyed = DataPlan.KeyedRows(values, 3, Keys);
            Check("KeyedRows: rows with a key value, sheet row numbers, header repeat skipped",
                keyed.Count == 2 && keyed[0].Row == 4 && keyed[1].Row == 7);
            Check("KeyedRows: key spelling of the list, first column of a key, empty cells left out",
                keyed[0].Keys.Count == 1 && keyed[0].Keys["UID"] == "u1");
            Check("KeyedRows: numbers as text, several keys",
                keyed[1].Keys.Count == 2 && keyed[1].Keys["UID"] == "42" && keyed[1].Keys["Pipeline Reference"] == "L1");
            Check("KeyedRows: no key column", DataPlan.KeyedRows(new[] { R("A"), R("x") }, 1, Keys).Count == 0);
            Check("KeyedRows: no values", DataPlan.KeyedRows(new object[0][], 1, Keys).Count == 0);

            // FillsByBlocks: a fake column of fills (null = no fill); a block answers Mixed when its cells differ
            var column = new int?[1000];
            for (int i = 0; i < column.Length; i++) column[i] = i < 300 ? (int?)null : i < 650 ? 0x00B050 : i == 700 ? 255 : (int?)0xFFFF00;
            int reads = 0;
            Func<int, int, BlockFill> read = (offset, length) =>
            {
                reads++;
                var first = column[offset];
                for (int i = offset; i < offset + length; i++)
                    if (column[i] != first) return new BlockFill { Mixed = true };
                return new BlockFill { Color = first };
            };
            var fills = DataPlan.FillsByBlocks(column.Length, 256, read);
            Check("FillsByBlocks: every cell gets its own fill", fills.Length == column.Length && fills.SequenceEqual(column));
            Check("FillsByBlocks: far fewer reads than cells (" + reads + ")", reads > 0 && reads < 80);
            reads = 0;
            var uniform = DataPlan.FillsByBlocks(600, 256, (o, l) => { reads++; return new BlockFill { Color = 5 }; });
            Check("FillsByBlocks: a uniform column takes one read per chunk", reads == 3 && uniform.All(f => f == 5));
            var stubborn = DataPlan.FillsByBlocks(3, 256, (o, l) => new BlockFill { Mixed = true });
            Check("FillsByBlocks: a single cell answering Mixed is no fill", stubborn.Length == 3 && stubborn.All(f => f == null));
            reads = 0;
            Check("FillsByBlocks: nothing to read", DataPlan.FillsByBlocks(0, 256, (o, l) => { reads++; return new BlockFill(); }).Length == 0 && reads == 0);

            // CheckHeader
            var check = DataPlan.CheckHeader(new object[] { "uid", null, "Color", " ", "UID" }, Keys);
            Check("CheckHeader: non-empty cells in order, the first naming a key gets it",
                check.Cells.Count == 3 && check.Cells[0].Key == "uid" && check.Cells[0].Value == "UID"
                && check.Cells[1].Key == "Color" && check.Cells[1].Value == null && check.Cells[2].Value == null);
            Check("CheckHeader: missing keys in list order", check.Missing.SequenceEqual(new[] { "Pipeline Reference", "Name" }));
            var none = DataPlan.CheckHeader(new object[] { "A" }, new[] { "Name", "name", "" });
            Check("CheckHeader: no match lists each missing key once", none.Missing.SequenceEqual(new[] { "Name" }) && none.Cells.Count == 1);
        }
    }
}
