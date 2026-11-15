// Last values read from a worksheet's used range, so the readers of whole sheets (reverse lookup, the Eşleşmeyenleri bul
// report) do not read up to 50 000 rows over COM again and again; the colouring and Modelden getir read only their rows and
// use just Version (change detection).  Pure logic, no Excel: the caller passes the read as a function.
using System;
using System.Collections.Generic;

namespace KTechAddons
{
    // Keys are workbookKey + "|" + sheetName.  At most `capacity` sheets are kept; the least recently used goes first.
    // Version(key) counts the invalidations of a sheet that change its data (it survives eviction): a caller notes it before
    // a slow step and compares afterwards to learn whether the sheet changed meanwhile.
    internal sealed class SheetCache
    {
        sealed class Entry
        {
            public string Address;
            public object[][] Values;
            public long Used;
        }

        readonly int capacity;
        readonly object gate = new object();
        readonly Dictionary<string, Entry> entries = new Dictionary<string, Entry>();
        readonly Dictionary<string, int> versions = new Dictionary<string, int>();
        long tick;

        public SheetCache(int capacity = 4)
        {
            this.capacity = Math.Max(1, capacity);
        }

        // The cached values for `key` when they were read from the same used-range `address`, else `read()` is called and
        // its result kept.  A different address means rows or columns moved, so that counts as a change (Version + 1).
        public object[][] Get(string key, string address, Func<object[][]> read)
        {
            lock (gate)
            {
                Entry e;
                if (entries.TryGetValue(key, out e))
                {
                    if (e.Address == address)
                    {
                        e.Used = ++tick;
                        return e.Values;
                    }
                    entries.Remove(key);
                    Bump(key);
                }
                var values = read();
                entries[key] = new Entry { Address = address, Values = values, Used = ++tick };
                Evict();
                return values;
            }
        }

        // The sheet's data changed (SheetChange, WorkbookBeforeClose): forget the values and bump the version.
        public void Drop(string key)
        {
            lock (gate)
            {
                entries.Remove(key);
                Bump(key);
            }
        }

        // Forget the values only.  For SheetCalculate: volatile formulas recalculate all the time, and that must not look
        // like a user change to a caller that compares versions (it would abort every fetch).
        public void Forget(string key)
        {
            lock (gate) entries.Remove(key);
        }

        // Every sheet of one workbook is dropped (each key's version is bumped), also the ones no longer cached.
        public void DropWorkbook(string workbookKey)
        {
            var prefix = workbookKey + "|";
            lock (gate)
            {
                var keys = new HashSet<string>(StringComparer.Ordinal);
                foreach (var k in entries.Keys) if (k.StartsWith(prefix, StringComparison.Ordinal)) keys.Add(k);
                foreach (var k in versions.Keys) if (k.StartsWith(prefix, StringComparison.Ordinal)) keys.Add(k);
                foreach (var k in keys)
                {
                    entries.Remove(k);
                    Bump(k);
                }
            }
        }

        public int Version(string key)
        {
            lock (gate)
            {
                int v;
                return versions.TryGetValue(key, out v) ? v : 0;
            }
        }

        void Bump(string key)
        {
            int v;
            versions.TryGetValue(key, out v);
            versions[key] = v + 1;
        }

        void Evict()
        {
            while (entries.Count > capacity)
            {
                string oldest = null;
                long oldestUsed = long.MaxValue;
                foreach (var kv in entries)
                    if (kv.Value.Used < oldestUsed) { oldestUsed = kv.Value.Used; oldest = kv.Key; }
                entries.Remove(oldest);
            }
        }
    }
}
