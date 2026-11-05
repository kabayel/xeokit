// Tests of the pure add-in logic (Bridge.cs), mirroring test/addin-logic.test.mjs.  No test framework: Main returns 1 on failure.
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using XktAddin;

namespace XktAddin.Tests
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
            try { Run(); }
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
                "Pipeline Reference", "Unique Spool", "SpoolNumber", "ISOKEY-Unique", "ISOKEY-SPL", "TestPackage", "UID",
                "External UCI", "Name", "Name or Tag", "LINE NO", "Weld Number", "Item Code" }));
        }
    }
}
