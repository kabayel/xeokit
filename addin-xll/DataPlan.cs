// Pure planning for the Excel data features (colour from the Color column, writing model attributes, the unmatched-rows
// report, the self-update package check).  No Excel, no WebView2: the COM side reads and writes, this decides what.
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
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

    // The key columns among the selected columns of the data sheet (the colour criterion).
    public sealed class ColumnChoice
    {
        public List<int> Columns = new List<int>();     // 0-based header indexes of the selected key columns, sheet order
        public List<string> Keys = new List<string>();  // the key attribute of each, aligned with Columns
        public List<string> Headers = new List<string>();   // the non-empty header texts of every selected column, sheet order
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
        public bool Filled;      // the cell is not empty now (writing it overwrites a value)
    }

    // What the values PlanWrite planned on cannot tell about a cell about to be written: it holds a formula (its result may
    // read as ""), an error value (#N/A ... reads as "" there), or a value they show as empty although the live Value2 is
    // not (Filled; the safety net from the cached reads, kept now that the answered rows are read live).
    public struct CellState
    {
        public bool Formula;
        public bool Error;
        public bool Filled;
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
        public int FormulaSkipped;   // planned cells left out because they hold a formula (GuardFormulas)
    }

    public sealed class ReportRow
    {
        public int Row;
        public Dictionary<string, string> Keys;
        public List<KeyValuePair<string, string>> Missing;   // key attribute, value found in no model
    }

    // Consecutive sheet rows of one column written with one Value2 array: Values[i] goes to row FirstRow + i.
    public sealed class WriteRun
    {
        public int FirstRow;
        public object[] Values;
    }

    // The page's "attributes" answer: the chosen attribute names, each row's values aligned with them, the
    // (component, attribute) pairs left out of a sum and the sheet rows no component matched.
    public sealed class FetchAnswer
    {
        public List<string> Names = new List<string>();
        public List<FetchedRow> Rows = new List<FetchedRow>();
        public int Skipped;
        public List<int> UnmatchedRows = new List<int>();
    }

    // The page's "checked" answer: how many rows were checked and the rows with values found in no model (Keys unset).
    public sealed class CheckAnswer
    {
        public int Total;
        public List<ReportRow> Rows = new List<ReportRow>();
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
        // sheet row and its key cells as RowsFromRange gives them.  A repeat of the header row is skipped.  `columns`
        // (0-based header indexes, null = all) limits the key columns to those headers, as SelectedKeyColumns gives them.
        // `readColumns` (null = whole rows) are the columns SparseValues read: a row is then a header repeat when its cells
        // in those columns equal the header's, and a row that was not read (null) is skipped.
        public static List<KeyedRow> KeyedRows(object[][] values, int usedRow, IList<string> keyAttributes, ICollection<int> columns = null,
            ICollection<int> readColumns = null)
        {
            var output = new List<KeyedRow>();
            if (values == null || values.Length == 0) return output;
            var header = values[0] ?? new object[0];
            var cols = Bridge.KeyColumns(Only(header, columns), keyAttributes);
            if (cols.Count == 0) return output;
            var headerText = header.Select(Bridge.Text).ToArray();
            var compared = readColumns == null ? null : readColumns.Where(c => c >= 0 && c < headerText.Length).Distinct().ToArray();
            for (int i = 1; i < values.Length; i++)
            {
                if (compared != null && values[i] == null) continue;
                var row = values[i] ?? new object[0];
                if (compared == null ? Bridge.IsHeaderRow(row, headerText) : SameAsHeader(row, headerText, compared)) continue;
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

        // The header with only the cells at `columns` kept (null: all of it), so KeyColumns sees only those.
        static object[] Only(object[] header, ICollection<int> columns)
        {
            if (columns == null) return header;
            var kept = new object[header.Length];
            foreach (var i in columns) if (i >= 0 && i < header.Length) kept[i] = header[i];
            return kept;
        }

        // A row read in only some columns repeats the header when its cells in those columns read as the header's.
        static bool SameAsHeader(object[] row, string[] headerText, int[] columns)
        {
            if (columns.Length == 0) return false;
            foreach (var c in columns)
                if (Bridge.Text(c < row.Length ? row[c] : null) != headerText[c]) return false;
            return true;
        }

        // ---- reading part of a sheet (1.2.3: Seçilenleri / Tümünü renklendir and Modelden getir on any sheet size) ----------

        // Sheet rows as blocks to read: runs of consecutive rows (RowRuns), and runs at most maxGap rows apart joined into one
        // block (the rows between are read too), so a scattered selection takes one read per block rather than one per run
        // and never reads more than the span of its rows.  Ascending, repeats count once.
        public static List<RowSpan> ReadBlocks(IEnumerable<int> rows, int maxGap)
        {
            var blocks = new List<RowSpan>();
            foreach (var run in RowRuns(rows ?? new int[0]))
            {
                if (blocks.Count > 0)
                {
                    var last = blocks[blocks.Count - 1];
                    long gap = (long)run.First - ((long)last.First + last.Count);
                    if (gap <= Math.Max(0, maxGap))
                    {
                        last.Count = run.First + run.Count - last.First;
                        blocks[blocks.Count - 1] = last;
                        continue;
                    }
                }
                blocks.Add(run);
            }
            return blocks;
        }

        // Part of a used range's values, laid out as the whole range would be: values[0] is `header` (sheet row usedRow) and
        // values[r - usedRow] sheet row r.  Only the rows of `rowBlocks` below the header are read, and in them only the
        // columns of `columnRuns` (0-based header indexes as (first, count), cut to the header).  A row is allocated only when
        // a cell read for it is not empty (null or ""; empty cells and the gap rows of a block stay a null row, which every
        // reader takes as empty), and then holds its cells up to the last column read (the others null).  The array ends at
        // the last row read.
        // read(sheet row, rows, first column index, columns) answers rows x columns cells: one call per block and column run.
        // KeyedRows (with readColumns), ColorRows and PlanWrite take the result like the whole range's values.
        public static object[][] SparseValues(object[] header, int usedRow, IList<RowSpan> rowBlocks, IList<RowSpan> columnRuns,
            Func<int, int, int, int, object[][]> read)
        {
            var h = header ?? new object[0];
            var rowParts = new List<RowSpan>();
            foreach (var b in rowBlocks ?? new RowSpan[0])
            {
                long from = Math.Max((long)b.First, (long)usedRow + 1), to = (long)b.First + b.Count - 1;
                if (to >= from) rowParts.Add(new RowSpan { First = (int)from, Count = (int)(to - from + 1) });
            }
            var colParts = new List<RowSpan>();
            foreach (var c in columnRuns ?? new RowSpan[0])
            {
                long from = Math.Max((long)c.First, 0), to = Math.Min((long)c.First + c.Count - 1, h.Length - 1L);
                if (to >= from) colParts.Add(new RowSpan { First = (int)from, Count = (int)(to - from + 1) });
            }
            if (colParts.Count == 0) rowParts.Clear();
            long end = rowParts.Count == 0 ? usedRow : rowParts.Max(p => (long)p.First + p.Count - 1);
            var values = new object[end - usedRow + 1][];
            values[0] = h;
            int width = colParts.Count == 0 ? 0 : colParts.Max(p => p.First + p.Count);
            foreach (var rows in rowParts)
                foreach (var cols in colParts)
                {
                    var cells = read(rows.First, rows.Count, cols.First, cols.Count) ?? new object[0][];
                    for (int i = 0; i < rows.Count && i < cells.Length; i++)
                    {
                        var got = cells[i];
                        if (got == null) continue;
                        int index = rows.First + i - usedRow;
                        var line = values[index];
                        for (int j = 0; j < cols.Count && j < got.Length; j++)
                        {
                            if (IsEmpty(got[j])) continue;   // a row stays null until it has a cell to hold (32-bit Excel: memory)
                            if (line == null) line = values[index] = new object[width];
                            line[cols.First + j] = got[j];
                        }
                    }
                }
            return values;
        }

        // The sent-row limit of Seçilenleri / Tümünü renklendir and Modelden getir: null when `rows` rows may go to the page,
        // else the status.  `selection`: the rows come from the selection (Seçilenleri, Modelden getir), else from the whole
        // sheet (Tümünü), which hidden rows narrow.
        public static string SentRowsLimit(int rows, int max, bool selection)
        {
            if (rows <= max) return null;
            return "Gönderilecek satır çok fazla (" + rows.ToString(CultureInfo.InvariantCulture) + "); en çok "
                + max.ToString(CultureInfo.InvariantCulture) + " — " + (selection ? "seçimi" : "filtreyle") + " daraltın.";
        }

        // ---- Seçilenleri renklendir / Tümünü renklendir --------------------------------------------------------------------

        // The key columns among the selected columns: columnAreas are the selection's areas as (first column, columns),
        // 1-based, every Ctrl area on its own (the columns between two areas are not selected); the header's first cell is
        // sheet column usedColumn.  Only the selected headers count, so a repeated key column counts when it is the one
        // selected.  Headers lists every selected non-empty header (for the "not a key column" status).
        public static ColumnChoice SelectedKeyColumns(object[] header, int usedColumn, IList<RowSpan> columnAreas, IList<string> keyAttributes)
        {
            var choice = new ColumnChoice();
            var h = header ?? new object[0];
            var selected = new SortedSet<int>();
            foreach (var a in columnAreas ?? new RowSpan[0])
            {
                long from = Math.Max((long)a.First - usedColumn, 0), to = Math.Min((long)a.First + a.Count - 1 - usedColumn, h.Length - 1L);
                for (long i = from; i <= to; i++) selected.Add((int)i);
            }
            foreach (var c in Bridge.KeyColumns(Only(h, selected), keyAttributes))
            {
                choice.Columns.Add(c.Index);
                choice.Keys.Add(c.Key);
            }
            foreach (var i in selected)
            {
                var text = Bridge.Text(h[i]).Trim();
                if (text.Length > 0) choice.Headers.Add(text);
            }
            return choice;
        }

        // Status when no selected column is a key column: the selected headers, at most three.
        public static string NotKeyColumnStatus(IList<string> headers)
        {
            var h = headers ?? new string[0];
            var list = h.Count == 0 ? "(başlık yok)" : string.Join(", ", h.Take(3)) + (h.Count > 3 ? ", …" : "");
            return "Seçili sütun bir anahtar sütun değil: " + list;
        }

        // The rows to colour as areas: Seçilenleri the selection's own areas, Tümünü every row below the header up to
        // lastRow (the selection only names the columns).  SelectedRows then leaves out the header and the hidden rows.
        public static List<RowSpan> ColorAreas(bool selectedOnly, IList<RowSpan> selection, int headerRow, int lastRow)
        {
            if (selectedOnly) return (selection ?? new RowSpan[0]).ToList();
            var areas = new List<RowSpan>();
            if (lastRow > headerRow) areas.Add(new RowSpan { First = headerRow + 1, Count = lastRow - headerRow });
            return areas;
        }

        // The Color cells to read: the runs of consecutive rows to colour, each cut to its first and last keyed row (a run
        // without one is dropped), so only the rows sent and the rows between them in the same run are read.
        public static List<RowSpan> FillRuns(IEnumerable<int> rows, IEnumerable<int> keyedRows)
        {
            var keyed = new SortedSet<int>(keyedRows ?? new int[0]);
            var runs = new List<RowSpan>();
            foreach (var run in RowRuns(rows ?? new int[0]))
            {
                var inside = keyed.GetViewBetween(run.First, run.First + run.Count - 1);
                if (inside.Count == 0) continue;
                runs.Add(new RowSpan { First = inside.Min, Count = inside.Max - inside.Min + 1 });
            }
            return runs;
        }

        // The fill of every row of `runs`, each run read as FillsByBlocks reads a column; read(sheet row, rows).
        public static Dictionary<int, int?> FillsOfRuns(IList<RowSpan> runs, int chunk, Func<int, int, BlockFill> read)
        {
            var fills = new Dictionary<int, int?>();
            foreach (var run in runs ?? new RowSpan[0])
            {
                var part = FillsByBlocks(run.Count, chunk, (offset, length) => read(run.First + offset, length));
                for (int i = 0; i < part.Length; i++) fills[run.First + i] = part[i];
            }
            return fills;
        }

        // The rows sent to the page: each keyed row with the fill (fills by sheet row; missing is no fill) and the text of
        // its own Color cell (values[0] is the header, on sheet row usedRow; colorColumn indexes the values).
        public static List<ColorRow> ColorRows(object[][] values, int usedRow, int colorColumn, IList<KeyedRow> keyed,
            IDictionary<int, int?> fills)
        {
            var rows = new List<ColorRow>(keyed.Count);
            foreach (var k in keyed)
            {
                int index = k.Row - usedRow;
                var line = values != null && index >= 0 && index < values.Length ? values[index] ?? new object[0] : new object[0];
                var text = colorColumn >= 0 && colorColumn < line.Length ? Bridge.Text(line[colorColumn]).Trim() : "";
                int? fill;
                if (fills == null || !fills.TryGetValue(k.Row, out fill)) fill = null;
                rows.Add(new ColorRow { Row = k.Row, Color = HexFromOle(fill), Text = text, Keys = k.Keys });
            }
            return rows;
        }

        // Status when no row is left to colour.  anyKeyed: some row that may be coloured (Seçilenleri: a selected row, Tümünü:
        // a row of the sheet) has a value in the criterion keys, but every such row is hidden.
        public static string NoColorRowsStatus(bool selectedOnly, bool anyKeyed, IList<string> keys)
        {
            var k = string.Join(", ", keys ?? new string[0]);
            if (anyKeyed) return (selectedOnly ? "Seçili görünür satırlarda " : "Görünen satırlarda ") + k + " değeri yok";
            return selectedOnly ? "Seçili satırlarda " + k + " değeri yok" : k + " değeri olan satır yok";
        }

        // "N satır, M renk gönderildi (ölçüt: key, ...)"
        public static string ColorizeStatus(int rows, int colors, IList<string> keys) =>
            rows.ToString(CultureInfo.InvariantCulture) + " satır, " + colors.ToString(CultureInfo.InvariantCulture)
            + " renk gönderildi (ölçüt: " + string.Join(", ", keys ?? new string[0]) + ")";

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

        // A selection that spans every row of the sheet (a whole column, or the whole sheet): sheetRows is
        // Worksheet.Rows.Count.  Such a selection is not sent to the model; a whole row is fine.
        public static bool IsWholeColumnSelection(int selRows, int sheetRows) => sheetRows > 0 && selRows >= sheetRows;

        // Sheet rows as runs of consecutive rows, ascending (repeats count once): one block read per run.
        public static List<RowSpan> RowRuns(IEnumerable<int> rows)
        {
            var runs = new List<RowSpan>();
            foreach (var r in new SortedSet<int>(rows))
            {
                if (runs.Count > 0 && runs[runs.Count - 1].First + runs[runs.Count - 1].Count == r)
                {
                    var last = runs[runs.Count - 1];
                    last.Count++;
                    runs[runs.Count - 1] = last;
                }
                else runs.Add(new RowSpan { First = r, Count = 1 });
            }
            return runs;
        }

        // The span from the first start to the last end of `spans` (the columns of every area); null when there is none.
        public static RowSpan? Hull(IList<RowSpan> spans)
        {
            if (spans == null || spans.Count == 0) return null;
            long first = spans.Min(s => (long)s.First), end = spans.Max(s => (long)s.First + s.Count);
            return new RowSpan { First = (int)first, Count = (int)(end - first) };
        }

        // The first `want` selected rows (SelectedRows: every area, below headerRow, up to lastRow, ascending) that are
        // not hidden (by a filter or by hand).  readHidden(row, rows) as for HiddenRows, null to leave nothing out (nothing
        // is read); the hidden rows are read a chunk at a time in sheet order and the reading stops once `want` rows are
        // found, so a long selection costs about as much as the rows it sends.
        public static List<int> FirstSelectedRows(IList<RowSpan> areas, int headerRow, int lastRow, int want, int chunk,
            Func<int, int, bool?> readHidden)
        {
            var selected = SelectedRows(areas, null, headerRow, lastRow);
            if (readHidden == null) return selected.Take(Math.Max(0, want)).ToList();
            var rows = new List<int>();
            chunk = Math.Max(1, chunk);
            foreach (var run in RowRuns(selected))
            {
                for (int start = 0; start < run.Count && rows.Count < want; start += chunk)
                {
                    int first = run.First + start, count = Math.Min(chunk, run.Count - start);
                    var hidden = HiddenRows(first, count, chunk, readHidden);
                    for (int r = first; r < first + count && rows.Count < want; r++)
                        if (!hidden.Contains(r)) rows.Add(r);
                }
                if (rows.Count >= want) break;
            }
            return rows;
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
            var header = used.Length > 0 ? used[0] : new object[0];
            int width = used.Length == 0 ? 0 : used.Max(r => r == null ? 0 : r.Length);
            int nextNew = width;
            var columns = AttributeColumns(header, keyAttributes, attrNames);
            for (int a = 0; a < attrNames.Count; a++)
            {
                int col;
                if (!columns.TryGetValue(a, out col)) continue;
                var name = attrNames[a];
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
                    bool filled = !IsEmpty(current);
                    cw.Cells.Add(new CellWrite { Row = fr.Row, Value = value, Filled = filled });
                    plan.Cells++;
                    if (filled) plan.Overwrites++;
                }
                if (cw.Cells.Count == 0) continue;
                if (cw.IsNew) nextNew++;
                plan.Columns.Add(cw);
            }
            return plan;
        }

        // The attributes PlanWrite considers (index in attrNames -> the first header column with the same canon form, -1 for
        // a new column): not empty, not a key attribute, the first of canon-equal names.
        static Dictionary<int, int> AttributeColumns(object[] header, IList<string> keyAttributes, IList<string> attrNames)
        {
            var keys = new HashSet<string>((keyAttributes ?? new string[0]).Select(Bridge.Canon));
            var h = header ?? new object[0];
            var columns = new Dictionary<int, int>();
            var done = new HashSet<string>();
            for (int a = 0; a < (attrNames ?? new string[0]).Count; a++)
            {
                var canon = Bridge.Canon(attrNames[a]);
                if (canon.Length == 0 || keys.Contains(canon) || !done.Add(canon)) continue;
                int col = -1;
                for (int c = 0; c < h.Length; c++)
                    if (Bridge.Canon(h[c]) == canon) { col = c; break; }
                columns[a] = col;
            }
            return columns;
        }

        // The existing columns (0-based header indexes, ascending) PlanWrite may write into: the cells to read of the
        // answered rows, so the plan needs the header and those cells only, not the whole used range.
        public static List<int> WriteColumns(object[] header, IList<string> keyAttributes, IList<string> attrNames) =>
            AttributeColumns(header, keyAttributes, attrNames).Values.Where(c => c >= 0).Distinct().OrderBy(c => c).ToList();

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

        // Sheet rows of `count` rows from `first` that are hidden, read a block at a time like FillsByBlocks: read(row, rows)
        // answers true (all hidden), false (none) or null (mixed); a mixed block is halved, a single row answering null is
        // visible.  The whole span is read once first: a sheet without hidden rows (the usual case, also a 162 000-row
        // one) then costs a single read, and only a mixed span is read chunk by chunk.
        public static HashSet<int> HiddenRows(int first, int count, int chunk, Func<int, int, bool?> read)
        {
            var hidden = new HashSet<int>();
            if (count <= 0) return hidden;
            chunk = Math.Max(1, chunk);
            if (count > chunk)
            {
                var whole = read(first, count);
                if (whole == false) return hidden;
                if (whole == true)
                {
                    for (int i = 0; i < count; i++) hidden.Add(first + i);
                    return hidden;
                }
            }
            for (int start = 0; start < count; start += chunk) Hidden(hidden, first + start, Math.Min(chunk, count - start), read);
            return hidden;
        }

        static void Hidden(HashSet<int> hidden, int row, int rows, Func<int, int, bool?> read)
        {
            var h = read(row, rows);
            if (h == null && rows > 1)
            {
                int half = rows / 2;
                Hidden(hidden, row, half, read);
                Hidden(hidden, row + half, rows - half, read);
                return;
            }
            if (h == true) for (int i = 0; i < rows; i++) hidden.Add(row + i);
        }

        // The cells of one column as runs of consecutive rows, ascending; when a row comes twice the last value wins.
        public static List<WriteRun> WriteRuns(IList<CellWrite> cells)
        {
            var byRow = new SortedDictionary<int, object>();
            foreach (var c in cells) byRow[c.Row] = c.Value;
            var runs = new List<WriteRun>();
            var values = new List<object>();
            int first = 0, last = 0;
            foreach (var kv in byRow)
            {
                if (values.Count > 0 && kv.Key != last + 1)
                {
                    runs.Add(new WriteRun { FirstRow = first, Values = values.ToArray() });
                    values.Clear();
                }
                if (values.Count == 0) first = kv.Key;
                values.Add(kv.Value);
                last = kv.Key;
            }
            if (values.Count > 0) runs.Add(new WriteRun { FirstRow = first, Values = values.ToArray() });
            return runs;
        }

        // The plan without the cells that hold a formula (E2 never overwrites a formula: ruling R9), counted in
        // FormulaSkipped; a cell holding an error value without a formula, or a live value the planned values show as empty, is
        // filled, so writing it is an overwrite.
        // state(column, row): column as in ColumnWrite.Column, row the sheet row.  Columns left without cells are dropped.
        public static WritePlan GuardFormulas(WritePlan plan, Func<int, int, CellState> state)
        {
            var guarded = new WritePlan { FormulaSkipped = plan.FormulaSkipped };
            foreach (var col in plan.Columns)
            {
                var kept = new ColumnWrite { Column = col.Column, Header = col.Header, IsNew = col.IsNew };
                foreach (var cell in col.Cells)
                {
                    var st = state(col.Column, cell.Row);
                    if (st.Formula)
                    {
                        guarded.FormulaSkipped++;
                        continue;
                    }
                    var c = cell;
                    c.Filled = cell.Filled || st.Error || st.Filled;
                    kept.Cells.Add(c);
                    guarded.Cells++;
                    if (c.Filled) guarded.Overwrites++;
                }
                if (kept.Cells.Count > 0) guarded.Columns.Add(kept);
            }
            return guarded;
        }

        // A planned cell's state from what Excel answers now: HasFormula and the live Value2 (null when not read).  Errors
        // arrive as Int32 codes; any value other than null or "" means the cell is filled, whatever the planned values said.
        public static CellState LiveState(bool formula, object value)
        {
            var text = value as string;
            return new CellState { Formula = formula, Error = value is int, Filled = value != null && (text == null || text.Length > 0) };
        }

        // A one-column range's Value2 or Formula as `count` cells: Excel answers a scalar for one cell and an object[,] (any
        // lower bounds) otherwise.
        public static object[] ColumnCells(object value, int count)
        {
            var cells = new object[Math.Max(0, count)];
            var grid = value as object[,];
            if (grid == null)
            {
                if (cells.Length > 0) cells[0] = value;
                return cells;
            }
            int r0 = grid.GetLowerBound(0), c0 = grid.GetLowerBound(1);
            for (int i = 0; i < cells.Length && r0 + i <= grid.GetUpperBound(0); i++) cells[i] = grid[r0 + i, c0];
            return cells;
        }

        // A cell's Formula text is a formula when it starts with "=" (a constant's Formula is the constant itself).
        public static bool IsFormula(object formula) => formula is string && ((string)formula).StartsWith("=", StringComparison.Ordinal);

        // Range.NumberFormat of a block: "@" (text) for every cell, null (mixed) or another format.
        public static bool IsTextFormat(object numberFormat) => numberFormat as string == "@";

        // Text to write into a block: as is when every cell is formatted as text (Excel keeps it as text there and an
        // apostrophe would be stored literally: ruling R10), else ExcelText (also when the formats are mixed).
        public static string TextFor(string s, bool textFormat) => textFormat ? s ?? "" : ExcelText(s);

        // Sheet rows that get at least one cell written.
        public static int UpdatedRows(WritePlan plan) =>
            plan.Columns.SelectMany(c => c.Cells.Select(x => x.Row)).Distinct().Count();

        // Text for a Value2 write that Excel keeps as the same text: a leading apostrophe (Excel's text prefix, not part of
        // the value) when Excel would otherwise read it as a formula (=, +, -, @), a number or date (digits with only
        // separators, signs, % and an exponent e), or a truth value.  Dates spelled with month names are not caught.
        public static string ExcelText(string s)
        {
            if (string.IsNullOrEmpty(s)) return s ?? "";
            char c = s[0];
            bool formula = c == '=' || c == '+' || c == '-' || c == '@';
            var t = s.Trim();
            bool numeric = t.Any(char.IsDigit) && t.All(ch => char.IsDigit(ch) || " .,/:-+%()eE".IndexOf(ch) >= 0);
            var u = t.ToUpperInvariant();
            bool truth = u == "TRUE" || u == "FALSE" || u == "DOĞRU" || u == "YANLIŞ";
            return formula || numeric || truth ? "'" + s : s;
        }

        // Hyperlink target of a cell in column A: 'Sheet name'!A7, an apostrophe in the name doubled.
        public static string SheetLink(string sheet, int row) =>
            "'" + (sheet ?? "").Replace("'", "''") + "'!A" + row.ToString(CultureInfo.InvariantCulture);

        // The overwrite question of the attribute write (spec E2 step 5), with the formula cells left out when there are any.
        public static string WritePrompt(int cells, int overwrites, int formulaSkipped = 0) =>
            cells.ToString(CultureInfo.InvariantCulture) + " hücre yazılacak; " + overwrites.ToString(CultureInfo.InvariantCulture)
            + " dolu hücrenin üzerine yazılacak" + (formulaSkipped > 0 ? "; " + FormulaText(formulaSkipped) : "")
            + ". Devam edilsin mi?  (Bu işlem Ctrl+Z ile geri alınamaz.)";

        // "{k} formüllü hücre atlandı"
        public static string FormulaText(int formulaSkipped) =>
            formulaSkipped.ToString(CultureInfo.InvariantCulture) + " formüllü hücre atlandı";

        // Status after the write: "N satır güncellendi", plus the unmatched rows, the skipped values and the formula cells
        // left out when not zero.
        public static string FetchStatus(int updatedRows, int unmatchedRows, int skipped, int formulaSkipped = 0)
        {
            var parts = new List<string> { updatedRows.ToString(CultureInfo.InvariantCulture) + " satır güncellendi" };
            if (unmatchedRows > 0) parts.Add(unmatchedRows.ToString(CultureInfo.InvariantCulture) + " satır modelde bulunamadı");
            if (skipped > 0) parts.Add(skipped.ToString(CultureInfo.InvariantCulture) + " bileşende sayı yoktu");
            if (formulaSkipped > 0) parts.Add(FormulaText(formulaSkipped));
            return string.Join(", ", parts);
        }

        // { columns: [{ name, mode }], rows: [{ row, values }], skipped, unmatchedRows: [row] } as JavaScriptSerializer gives
        // it (objects are dictionaries, arrays object[], numbers int / long / decimal).  Values become double, string or null;
        // rows without a usable row number are left out.
        public static FetchAnswer ParseAttributes(IDictionary<string, object> message)
        {
            var answer = new FetchAnswer();
            if (message == null) return answer;
            foreach (var item in Items(message, "columns"))
            {
                var col = item as IDictionary<string, object>;
                object name;
                answer.Names.Add(col != null && col.TryGetValue("name", out name) ? Convert.ToString(name, CultureInfo.InvariantCulture) ?? "" : "");
            }
            foreach (var item in Items(message, "rows"))
            {
                var r = item as IDictionary<string, object>;
                object rowValue;
                int? row = r != null && r.TryGetValue("row", out rowValue) ? Int(rowValue) : null;
                if (row == null) continue;
                var values = Items(r, "values").Select(JsonCell).ToArray();
                answer.Rows.Add(new FetchedRow { Row = row.Value, Values = values });
            }
            object skipped;
            answer.Skipped = message.TryGetValue("skipped", out skipped) ? Int(skipped) ?? 0 : 0;
            foreach (var item in Items(message, "unmatchedRows"))
            {
                var row = Int(item);
                if (row != null) answer.UnmatchedRows.Add(row.Value);
            }
            return answer;
        }

        // { total, rows: [{ row, missing: [{ attr, value }] }] } -> the rows in sheet order (Keys left for the caller).
        public static CheckAnswer ParseChecked(IDictionary<string, object> message)
        {
            var answer = new CheckAnswer();
            if (message == null) return answer;
            object total;
            answer.Total = message.TryGetValue("total", out total) ? Int(total) ?? 0 : 0;
            foreach (var item in Items(message, "rows"))
            {
                var r = item as IDictionary<string, object>;
                object rowValue;
                int? row = r != null && r.TryGetValue("row", out rowValue) ? Int(rowValue) : null;
                if (row == null) continue;
                var missing = new List<KeyValuePair<string, string>>();
                foreach (var m in Items(r, "missing"))
                {
                    var d = m as IDictionary<string, object>;
                    if (d == null) continue;
                    object attr, value;
                    d.TryGetValue("attr", out attr);
                    d.TryGetValue("value", out value);
                    missing.Add(new KeyValuePair<string, string>(Convert.ToString(attr, CultureInfo.InvariantCulture) ?? "",
                        Convert.ToString(value, CultureInfo.InvariantCulture) ?? ""));
                }
                answer.Rows.Add(new ReportRow { Row = row.Value, Missing = missing });
            }
            answer.Rows.Sort((a, b) => a.Row.CompareTo(b.Row));
            return answer;
        }

        static object[] Items(IDictionary<string, object> d, string name)
        {
            object v;
            return d != null && d.TryGetValue(name, out v) && v is object[] ? (object[])v : new object[0];
        }

        static bool IsNumber(object v) =>
            v is int || v is long || v is decimal || v is double || v is float || v is short || v is byte;

        static int? Int(object v)
        {
            if (!IsNumber(v)) return null;
            var d = Convert.ToDouble(v, CultureInfo.InvariantCulture);
            if (d < int.MinValue || d > int.MaxValue || d != Math.Floor(d)) return null;
            return (int)d;
        }

        // A JSON value as a cell value: numbers as double, text as is, true/false as text, anything else nothing.
        static object JsonCell(object v)
        {
            if (v == null) return null;
            if (IsNumber(v)) return Convert.ToDouble(v, CultureInfo.InvariantCulture);
            if (v is string) return v;
            if (v is bool) return (bool)v ? "true" : "false";
            return null;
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

        // The full path an entry of the update package is extracted to, inside the folder `stage`; null when it would land
        // outside it (or on the folder itself), or when the name has a ':' anywhere (a drive, an alternate data stream) or
        // characters a path cannot hold.  A name ending with / or \ is a folder and keeps its trailing \.
        public static string StageEntryPath(string stage, string entryName)
        {
            if (string.IsNullOrEmpty(stage) || string.IsNullOrEmpty(entryName) || entryName.IndexOf(':') >= 0) return null;
            try
            {
                var root = Path.GetFullPath(stage).TrimEnd('\\') + "\\";
                var full = Path.GetFullPath(Path.Combine(root, entryName.Replace('/', '\\')));
                return full.Length > root.Length && full.StartsWith(root, StringComparison.OrdinalIgnoreCase) ? full : null;
            }
            catch (ArgumentException)
            {
                return null;   // invalid characters
            }
            catch (NotSupportedException)
            {
                return null;
            }
            catch (PathTooLongException)
            {
                return null;
            }
        }
    }
}
