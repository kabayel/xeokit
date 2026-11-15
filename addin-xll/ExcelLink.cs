// COM side of the add-in for one viewer pane: Excel selection -> "show" message, viewer "picked" rows -> Excel selection,
// and the "Model verisi" requests (colour from the Color column by the selected columns, uncolour, clear, key columns;
// fetch and the unmatched-row report are in DataCommands.cs).  Also reads the "Ayarlar" sheet (Sunucu, Sayfa).  The decisions live in Bridge and
// DataPlan; this class only moves values in and out.
// Whole-sheet reads (reverse lookup, Eşleşmeyenleri bul) go through one SheetCache, which Excel's change events invalidate
// (AddIn wires them); the colouring and Modelden getir read only the header and the rows and columns they send (ReadRows).
// Excel raises its events on its main thread and SheetSelectionChange fires synchronously inside Select(), so a plain flag
// keeps our own selection from being sent back to the viewer.
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace KTechAddons
{
    internal sealed partial class ExcelLink
    {
        const int RowLimit = 500;           // the server's /api/find limit
        const int ReverseMaxRows = 50000;   // bigger sheets: no reverse lookup, no report; at most this many rows sent (colour, fetch)
        const int ReadGap = 256;            // selected rows at most this far apart are read as one block (DataPlan.ReadBlocks)
        const string SettingsSheetCanon = "AYARLAR";
        const int ColorChunk = 256;         // Color cells read as one block before a mixed block is halved
        const int XlColorIndexNone = -4142;
        const int HeaderLinesShown = 40;    // header cells listed in the key column dialog

        readonly Excel.Application app;
        readonly ViewerPane pane;
        readonly JavaScriptSerializer serializer = new JavaScriptSerializer { MaxJsonLength = int.MaxValue };
        readonly SheetCache cache = new SheetCache();   // used-range values of the sheets read whole
        bool selecting;    // up while OnPicked moves the Excel selection
        string lastShow;   // the last "show" message, sent again when the page becomes ready

        public ExcelLink(Excel.Application app, ViewerPane pane)
        {
            this.app = app;
            this.pane = pane;
        }

        // SheetSelectionChange: sends the selected rows of the data sheet to the viewer.  Never throws.
        public void OnSelectionChange(Excel.Worksheet sh, Excel.Range target)
        {
            try
            {
                Send(sh, target);
            }
            catch (Exception ex)
            {
                Log.Write("selection error " + ex.Message + " [" + ex.GetType().FullName + "]");
            }
        }

        // The page is ready (first load or after a login): send the current selection, or else the last rows sent.
        public void OnReady()
        {
            ForgetRequests();   // a reloaded page answers no request sent to the previous one
            try
            {
                var sheet = (object)app.ActiveSheet as Excel.Worksheet;
                var selection = (object)app.Selection as Excel.Range;
                if (sheet != null && selection != null && Send(sheet, selection)) return;
                if (lastShow == null) return;
                pane.PostShow(lastShow);
                Log.Write("show resent");
            }
            catch (Exception ex)
            {
                Log.Write("ready error " + ex.Message + " [" + ex.GetType().FullName + "]");
            }
        }

        // The viewer's "picked" message (raw JSON): selects the matching rows of the data sheet.  Never throws.
        public void OnPicked(string json)
        {
            List<Dictionary<string, string>> picked;
            List<string> pickedValues;
            try
            {
                picked = PickedRows(json);
                pickedValues = PickedValues(json);
            }
            catch (Exception ex)
            {
                Log.Write("picked error " + ex.Message + " [" + ex.GetType().FullName + "]");
                return;
            }
            if (picked.Count == 0 && pickedValues.Count == 0) return;
            Log.Write("picked " + picked.Count + " rows, " + pickedValues.Count + " values");
            selecting = true;
            try
            {
                SelectRows(picked, pickedValues);
            }
            catch (Exception ex)
            {
                Log.Write("select error " + ex.Message + " [" + ex.GetType().FullName + "]");
                pane.ShowStatus("Excel satırı seçilemedi: " + ex.Message);
            }
            finally
            {
                selecting = false;
            }
        }

        // ---- sheet cache: Excel's events (see AddIn) -------------------------------------------------------------------

        // SheetChange (edits, paste, the add-in's own writes): the sheet's values are gone and its version moves on.
        public void OnSheetChanged(Excel.Worksheet sh)
        {
            if (sh != null) cache.Drop(SheetKey(sh));
        }

        // SheetCalculate: formula results may differ, so the values are read again; not a change of the sheet's data.
        public void OnSheetCalculated(Excel.Worksheet sh)
        {
            if (sh != null) cache.Forget(SheetKey(sh));
        }

        // WorkbookBeforeClose: every sheet of the workbook is dropped.
        public void OnWorkbookClosing(Excel.Workbook wb)
        {
            if (wb != null) cache.DropWorkbook(AddIn.WorkbookKey(wb));
        }

        static string SheetKey(Excel.Worksheet sh)
        {
            var workbook = (object)sh.Parent as Excel.Workbook;
            return (workbook == null ? "" : AddIn.WorkbookKey(workbook)) + "|" + sh.Name;
        }

        // Values of the sheet's used range, from the cache while the sheet has not changed and its used range is the same.
        object[][] UsedValues(Excel.Worksheet sheet, Excel.Range used)
        {
            string address = used.Address;
            return cache.Get(SheetKey(sheet), address, () =>
            {
                var watch = Stopwatch.StartNew();
                var values = Values(used);
                Log.Write("sheet read " + sheet.Name + " " + address + ": " + values.Length + " rows, " + watch.ElapsedMilliseconds + " ms");
                return values;
            });
        }

        // Sheet rows `rows` in the columns `columns` (0-based header indexes) only, laid out as UsedValues would give them
        // (DataPlan.SparseValues): one Value2 read per block of nearby rows (ReadGap) and run of adjacent columns, never the
        // whole used range.  Not cached: the selection-based requests read live cells.
        static object[][] ReadRows(Excel.Worksheet sheet, int usedRow, int usedColumn, object[] header, IEnumerable<int> rows,
            IEnumerable<int> columns, out int reads)
        {
            int n = 0;
            var values = DataPlan.SparseValues(header, usedRow, DataPlan.ReadBlocks(rows, ReadGap), DataPlan.RowRuns(columns),
                (row, count, column, width) =>
                {
                    n++;
                    return Values(Block(sheet, row, usedColumn + column, count, width));
                });
            reads = n;
            return values;
        }

        // ---- "Model verisi" requests (ribbon) ---------------------------------------------------------------------------

        // Seçilenleri renklendir: the selected visible rows; Tümünü renklendir: every row of the data sheet (only the visible
        // ones on a filtered sheet).  Either way the selected columns are the criterion: each row goes to the page with only
        // the key cells of the selected key columns, and with the fill colour of its own Color cell as the user sees it
        // (conditional formatting counts, no fill is white; the Color column need not be selected).  Never throws.
        public void ColorizeSelected() => Colorize(true);

        public void ColorizeAll() => Colorize(false);

        void Colorize(bool selectedOnly)
        {
            var what = selectedOnly ? "colorize selected" : "colorize all";
            try
            {
                string problem;
                var sheet = DataSheet(out problem);
                if (sheet == null)
                {
                    pane.ShowStatus(problem);
                    Log.Write(what + " skipped: " + problem);
                    return;
                }
                var selection = (object)app.Selection as Excel.Range;
                if (selection == null || SheetKey(selection.Worksheet) != SheetKey(sheet))
                {
                    pane.ShowStatus(selectedOnly ? "Seçilenleri renklendir: \"" + sheet.Name + "\" sayfasında satırları seçin"
                        : "Tümünü renklendir: \"" + sheet.Name + "\" sayfasında ölçüt sütununu seçin");
                    Log.Write(what + " skipped: the selection is not on the data sheet");
                    return;
                }
                // Never the whole used range: the header row, then only the criterion and Color cells of the rows to colour.
                var used = sheet.UsedRange;
                int usedRow = used.Row, usedColumn = used.Column, usedRows = used.Rows.Count, lastRow = usedRow + usedRows - 1;
                var keys = KeyAttributes.Current;
                var header = Values(Block(sheet, usedRow, usedColumn, 1, used.Columns.Count))[0];
                if (!Bridge.HasKeyColumn(header, keys))
                {
                    NoKeyColumn(keys);
                    return;
                }
                int colorColumn = DataPlan.FindColorColumn(header);
                if (colorColumn < 0)
                {
                    pane.ShowStatus("Color sütunu yok");
                    Log.Write(what + " skipped: no Color column");
                    return;
                }

                // The selected columns are the criterion (every area; a whole column is fine here).
                var rowAreas = new List<RowSpan>();
                var colAreas = new List<RowSpan>();
                foreach (object item in selection.Areas)
                {
                    var area = item as Excel.Range;
                    if (area == null) continue;
                    rowAreas.Add(new RowSpan { First = area.Row, Count = area.Rows.Count });
                    colAreas.Add(new RowSpan { First = area.Column, Count = area.Columns.Count });
                }
                var choice = DataPlan.SelectedKeyColumns(header, usedColumn, colAreas, keys);
                if (choice.Columns.Count == 0)
                {
                    pane.ShowStatus(DataPlan.NotKeyColumnStatus(choice.Headers));
                    Log.Write(what + " skipped: no key column selected (" + string.Join(", ", choice.Headers) + ")");
                    return;
                }
                // The rows that may be coloured (Seçilenleri: the selected rows; Tümünü: every data row), read in the criterion
                // columns and the Color column only; a 162 000-row sheet stays fast, and its size is no limit by itself.
                var areas = DataPlan.ColorAreas(selectedOnly, rowAreas, usedRow, lastRow);
                var candidates = DataPlan.SelectedRows(areas, null, usedRow, lastRow);
                var readColumns = choice.Columns.Concat(new[] { colorColumn }).Distinct().ToList();
                var readWatch = Stopwatch.StartNew();
                int valueReads;
                var cells = ReadRows(sheet, usedRow, usedColumn, header, candidates, readColumns, out valueReads);
                var inAreas = new HashSet<int>(candidates);
                var keyed = DataPlan.KeyedRows(cells, usedRow, keys, choice.Columns, readColumns).Where(k => inAreas.Contains(k.Row)).ToList();
                Log.Write(what + ": " + candidates.Count + " rows read in " + readColumns.Count + " columns, " + valueReads + " reads, "
                    + readWatch.ElapsedMilliseconds + " ms (sheet " + usedRows + " rows)");
                bool anyKeyed = keyed.Count > 0;
                if (anyKeyed)
                {
                    // The rows to colour, without the rows a filter hides; hidden rows are read only on a filtered sheet and
                    // only between the first and the last keyed row.
                    int from = keyed[0].Row - 1, to = keyed[keyed.Count - 1].Row;
                    bool filtered = Filtered(sheet);
                    var hidden = filtered ? HiddenRowsIn(sheet, areas, from, to) : new HashSet<int>();
                    var chosen = DataPlan.SelectedRows(areas, hidden, from, to);
                    var wanted = new HashSet<int>(chosen);
                    keyed = keyed.Where(k => wanted.Contains(k.Row)).ToList();
                    Log.Write(what + ": " + chosen.Count + " rows chosen" + (filtered ? ", " + hidden.Count + " hidden left out" : ""));

                    // At most ReverseMaxRows rows go to the page: the rows that will be sent count, not the sheet.
                    var tooMany = DataPlan.SentRowsLimit(keyed.Count, ReverseMaxRows, selectedOnly);
                    if (tooMany != null)
                    {
                        pane.ShowStatus(tooMany);
                        Log.Write(what + " skipped: " + keyed.Count + " rows to send, at most " + ReverseMaxRows);
                        return;
                    }

                    if (keyed.Count > 0)
                    {
                        // Fill colours of the Color cells of the rows sent, a block at a time per run of consecutive rows.
                        var watch = Stopwatch.StartNew();
                        var runs = DataPlan.FillRuns(chosen, keyed.Select(k => k.Row));
                        int column = usedColumn + colorColumn, reads = 0;
                        var fills = DataPlan.FillsOfRuns(runs, ColorChunk, (row, length) =>
                        {
                            reads++;
                            return ReadFill(sheet, row, column, length);
                        });
                        Log.Write(what + ": " + reads + " colour reads for " + fills.Count + " cells in " + runs.Count + " runs, "
                            + watch.ElapsedMilliseconds + " ms");
                        PostColorize(what, DataPlan.ColorRows(cells, usedRow, colorColumn, keyed, fills), choice.Keys);
                        return;
                    }
                }
                pane.ShowStatus(DataPlan.NoColorRowsStatus(selectedOnly, anyKeyed, choice.Keys));
                Log.Write(what + " skipped: no " + (anyKeyed ? "visible " + (selectedOnly ? "selected " : "") : "") + "rows with a value in "
                    + string.Join(", ", choice.Keys));
            }
            catch (Exception ex)
            {
                Log.Write(what + " error " + ex.Message + " [" + ex.GetType().FullName + "]");
                pane.ShowStatus("Renklendirilemedi: " + ex.Message);
            }
        }

        // The "colorize" message: the rows grouped by colour, each with only the criterion keys.
        void PostColorize(string what, List<ColorRow> rows, IList<string> criterion)
        {
            var groups = DataPlan.GroupByColor(rows);
            pane.Post(new Dictionary<string, object>
            {
                { "type", "colorize" },
                { "groups", groups.Select(g => new Dictionary<string, object>
                    {
                        { "color", g.Color },
                        { "label", g.Label },
                        { "rows", g.Rows.Select(r => new Dictionary<string, object> { { "row", r.Row }, { "keys", r.Keys } }).ToList() },
                    }).ToList() },
            });
            pane.ShowStatus(DataPlan.ColorizeStatus(rows.Count, groups.Count, criterion));
            Log.Write(what + " " + rows.Count + " rows, " + groups.Count + " colours, keys " + string.Join(", ", criterion));
        }

        // Renkleri kaldır: the model's own colours come back (the page does it).
        public void Uncolor()
        {
            pane.Post(new Dictionary<string, object> { { "type", "uncolor" } });
            Log.Write("uncolor");
        }

        // Seçimi temizle: the 3D selection is cleared.
        public void ClearSelection()
        {
            pane.Post(new Dictionary<string, object> { { "type", "clear" } });
            Log.Write("clear");
        }

        // Anahtar sütunlar: the key attribute list and, for the data sheet's header, which cells name a key and which keys
        // no cell names.  Never throws.
        public void ShowKeyColumns()
        {
            var keys = KeyAttributes.Current;
            var text = new StringBuilder();
            text.AppendLine("Anahtar öznitelikler (" + keys.Count + "):");
            text.AppendLine("  " + string.Join(", ", keys));
            text.AppendLine();
            try
            {
                string problem;
                var sheet = DataSheet(out problem);
                if (sheet == null)
                {
                    text.AppendLine(problem);
                }
                else
                {
                    var used = sheet.UsedRange;
                    var header = Values(Block(sheet, used.Row, used.Column, 1, used.Columns.Count))[0];
                    var check = DataPlan.CheckHeader(header, keys);
                    text.AppendLine("\"" + sheet.Name + "\" sayfasının başlıkları (satır " + used.Row + ", ✓ = anahtar sütun):");
                    if (check.Cells.Count == 0) text.AppendLine("  (başlık yok)");
                    foreach (var cell in check.Cells.Take(HeaderLinesShown))
                        text.AppendLine(cell.Value == null ? "      " + cell.Key
                            : "  ✓  " + cell.Key + (cell.Key == cell.Value ? "" : "  (" + cell.Value + ")"));
                    if (check.Cells.Count > HeaderLinesShown)
                        text.AppendLine("  … ve " + (check.Cells.Count - HeaderLinesShown) + " sütun daha");
                    text.AppendLine();
                    if (check.Cells.All(c => c.Value == null))
                        text.AppendLine("Başlıklar anahtar listesiyle eşleşmiyor: hiçbir sütun bir anahtar özniteliğin adını taşımıyor.");
                    text.AppendLine(check.Missing.Count == 0 ? "Her anahtar öznitelik için bir sütun var."
                        : "Sayfada sütunu olmayan anahtarlar: " + string.Join(", ", check.Missing));
                }
            }
            catch (Exception ex)
            {
                Log.Write("keys error " + ex.Message + " [" + ex.GetType().FullName + "]");
                text.AppendLine("Sayfa okunamadı: " + ex.Message);
            }
            Log.Write("key columns shown");
            MessageBox.Show(text.ToString(), "Anahtar sütunlar", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        // The page's "colorized" answer: its counts on the status line.  Never throws.
        public void OnColorized(string json)
        {
            try
            {
                var message = serializer.DeserializeObject(json) as Dictionary<string, object>;
                if (message == null) return;
                long objects = 0;
                object value;
                if (message.TryGetValue("groups", out value))
                    foreach (var item in value as object[] ?? new object[0])
                    {
                        var g = item as Dictionary<string, object>;
                        object n;
                        if (g != null && g.TryGetValue("objects", out n)) objects += Convert.ToInt64(n, CultureInfo.InvariantCulture);
                    }
                long unmatched = message.TryGetValue("unmatchedRows", out value) ? Convert.ToInt64(value, CultureInfo.InvariantCulture) : 0;
                pane.ShowStatus(objects + " bileşen renklendirildi, " + unmatched + " satır modelde bulunamadı");
                Log.Write("colorized " + objects + " objects, " + unmatched + " rows unmatched");
            }
            catch (Exception ex)
            {
                Log.Write("colorized error " + ex.Message + " [" + ex.GetType().FullName + "]");
            }
        }

        // The data sheet of the active workbook: the Ayarlar "Sayfa" sheet when set (never Ayarlar or the report sheet
        // itself), else the active sheet unless that is Ayarlar or the report sheet.  null with the reason in `problem`.
        Excel.Worksheet DataSheet(out string problem)
        {
            problem = null;
            var workbook = app.ActiveWorkbook;
            if (workbook == null)
            {
                problem = "Açık çalışma kitabı yok";
                return null;
            }
            var named = FindSheet(workbook, Bridge.ReadSheetSetting(SettingsRows(workbook)));
            if (named != null && !Bridge.ShouldHandle(named.Name, null))
            {
                problem = "Ayarlar'daki Sayfa \"" + named.Name + "\" bir veri sayfası değil";
                return null;
            }
            if (named != null) return named;
            var sheet = (object)app.ActiveSheet as Excel.Worksheet;
            if (sheet == null)
            {
                problem = "Etkin sayfa bir çalışma sayfası değil";
                return null;
            }
            if (!Bridge.ShouldHandle(sheet.Name, null))
            {
                problem = "\"" + sheet.Name + "\" bir veri sayfası değil: veri sayfasını seçin";
                return null;
            }
            return sheet;
        }

        void NoKeyColumn(IList<string> keys)
        {
            pane.ShowStatus("Başlıklar anahtar listesiyle eşleşmiyor: " + string.Join(", ", keys));
            Log.Write("skipped: no key column");
        }

        // The displayed fill of `rows` cells of one column: Mixed when they differ (Excel answers null), no fill when the
        // colour index is xlColorIndexNone, else the colour.
        static BlockFill ReadFill(Excel.Worksheet sheet, int row, int column, int rows)
        {
            var interior = Block(sheet, row, column, rows, 1).DisplayFormat.Interior;
            object index = interior.ColorIndex;
            if (index == null || index is DBNull) return new BlockFill { Mixed = true };
            if (Convert.ToInt32(index, CultureInfo.InvariantCulture) == XlColorIndexNone) return new BlockFill { Color = null };
            object color = interior.Color;
            if (color == null || color is DBNull) return new BlockFill { Mixed = true };
            return new BlockFill { Color = Convert.ToInt32(color, CultureInfo.InvariantCulture) };
        }

        // The selected rows of the data sheet go to the viewer as "show": every area, only the selected columns as keys,
        // no rows hidden by a filter, at most RowLimit; a whole-column selection is not sent.  True when a "show" was posted.
        bool Send(Excel.Worksheet sh, Excel.Range target)
        {
            if (selecting)
            {
                Log.Write("ignored while selecting");
                return false;
            }
            if (sh == null || target == null) return false;
            var workbook = (object)sh.Parent as Excel.Workbook;
            var dataSheet = workbook == null ? null : DataSheetName(workbook);
            if (!Bridge.ShouldHandle(sh.Name, dataSheet))
            {
                Log.Write("show skipped: " + (Bridge.Canon(sh.Name) == SettingsSheetCanon ? "sheet Ayarlar" : "other sheet"));
                return false;
            }

            // Every area of the selection counts.  A whole column (or the whole sheet) would send the first rows of the
            // sheet and load their models, so it is not sent at all; a whole row is fine.
            var rowAreas = new List<RowSpan>();
            var colAreas = new List<RowSpan>();
            int sheetRows = sh.Rows.Count;
            foreach (object item in target.Areas)
            {
                var area = item as Excel.Range;
                if (area == null) continue;
                int areaRows = area.Rows.Count;
                if (DataPlan.IsWholeColumnSelection(areaRows, sheetRows))
                {
                    pane.ShowStatus("Sütun seçimi modelde gösterilmez.");
                    Log.Write("show skipped: whole column");
                    return false;
                }
                rowAreas.Add(new RowSpan { First = area.Row, Count = areaRows });
                colAreas.Add(new RowSpan { First = area.Column, Count = area.Columns.Count });
            }
            var colHull = DataPlan.Hull(colAreas);
            if (colHull == null) return false;

            var used = sh.UsedRange;
            int usedRow = used.Row, usedColumn = used.Column, usedRows = used.Rows.Count, columns = used.Columns.Count;
            int lastRow = usedRow + usedRows - 1;
            var colWindow = Bridge.ColumnWindow(colHull.Value.First, colHull.Value.Count, usedColumn, columns);
            if (colWindow == null)
            {
                pane.ShowStatus("");
                Log.Write("show skipped: empty");
                return false;
            }
            // The first row of the used range is the header, so rows and header line up even when the data starts at C3.
            usedColumn = colWindow.Value.Row;           // only the selected columns are keys (a whole row keeps them all)
            columns = colWindow.Value.Count;
            var keys = KeyAttributes.Current;
            var header = Values(Block(sh, usedRow, usedColumn, 1, columns))[0];
            if (!Bridge.HasKeyColumn(header, keys))
            {
                pane.ShowStatus("Başlıklar anahtar listesiyle eşleşmiyor: " + string.Join(", ", keys));
                Log.Write("show skipped: no key column");
                return false;
            }
            // Rows hidden by a filter are not sent (rows hidden by hand still are, as in Modelden getir); at most RowLimit.
            Func<int, int, bool?> readHidden = null;
            if (Filtered(sh)) readHidden = (row, n) => RowsHidden(sh, row, n);
            var chosen = DataPlan.FirstSelectedRows(rowAreas, usedRow, lastRow, RowLimit + 1, HiddenChunk, readHidden);
            bool capped = chosen.Count > RowLimit;
            if (capped) chosen.RemoveAt(chosen.Count - 1);
            if (chosen.Count == 0)
            {
                pane.ShowStatus("");
                Log.Write("show skipped: empty");
                return false;
            }
            var rows = new List<object[]>(chosen.Count);   // the key cells, one block read per run of consecutive rows
            foreach (var run in DataPlan.RowRuns(chosen)) rows.AddRange(Values(Block(sh, run.First, usedColumn, run.Count, columns)));
            var found = Bridge.RowsFromRange(header, rows.ToArray(), keys);
            if (found.Count == 0)
            {
                pane.ShowStatus("");
                Log.Write("show skipped: empty");
                return false;
            }

            var json = serializer.Serialize(new Dictionary<string, object> { { "type", "show" }, { "rows", found } });
            lastShow = json;
            pane.PostShow(json);
            Log.Write("show " + found.Count + " rows (" + rowAreas.Count + " areas" + (readHidden != null ? ", filtered" : "") + ")");
            if (capped)
            {
                pane.ShowStatus("İlk " + RowLimit + " satır gösteriliyor.");
                Log.Write("capped");
            }
            else
            {
                pane.ShowStatus("");
            }
            return true;
        }

        void SelectRows(List<Dictionary<string, string>> picked, List<string> pickedValues)
        {
            var workbook = app.ActiveWorkbook;
            if (workbook == null) return;
            var named = FindSheet(workbook, Bridge.ReadSheetSetting(SettingsRows(workbook)));
            var sheet = named ?? (object)app.ActiveSheet as Excel.Worksheet;
            if (sheet == null) return;   // a chart sheet is active

            var used = sheet.UsedRange;
            int usedRow = used.Row, usedColumn = used.Column, usedRows = used.Rows.Count, columns = used.Columns.Count;
            if (usedRows > ReverseMaxRows)
            {
                pane.ShowStatus("Sayfa çok büyük, satır aranmadı");
                Log.Write("selected 0 rows: sheet has " + usedRows + " rows");
                return;
            }
            var cells = UsedValues(sheet, used);
            // 0-based within the used range; 0 is the header.  Key-attribute rows and by-value matches are united.
            var hits = Bridge.FindRowIndexes(cells, 0, picked)
                .Union(Bridge.FindRowsByValues(cells, 0, KeyAttributes.Current, pickedValues)).OrderBy(r => r).ToList();
            if (hits.Count == 0)
            {
                pane.ShowStatus("Excel'de eşleşen satır yok");
                Log.Write("selected 0 rows");
                return;
            }

            // Value index i is sheet row usedRow + i (used.Rows[i + 1]).  Runs of consecutive rows become one block each, and
            // the blocks are joined with Union, so a single Select() covers them all.
            Excel.Range all = null;
            for (int i = 0; i < hits.Count; )
            {
                int from = hits[i], to = from;
                while (i + 1 < hits.Count && hits[i + 1] == to + 1)
                {
                    i++;
                    to++;
                }
                i++;
                var block = Block(sheet, usedRow + from, usedColumn, to - from + 1, columns);
                all = all == null ? block : app.Union(all, block);
            }
            if (named != null) ((Excel._Worksheet)sheet).Activate();   // a selection can only be made on the active sheet
            all.Select();
            pane.ShowStatus(hits.Count == 1 ? "Excel satırı seçildi" : hits.Count + " satır seçildi");
            Log.Write("selected " + hits.Count + " rows");
        }

        // { "type": "picked", "rows": [ { key: value } ] } -> rows with text values.
        List<Dictionary<string, string>> PickedRows(string json)
        {
            var rows = new List<Dictionary<string, string>>();
            var message = serializer.DeserializeObject(json) as Dictionary<string, object>;
            object value;
            if (message == null || !message.TryGetValue("rows", out value)) return rows;
            foreach (var item in value as object[] ?? new object[0])
            {
                var fields = item as Dictionary<string, object>;
                if (fields == null) continue;
                var row = new Dictionary<string, string>();
                foreach (var kv in fields) row[kv.Key] = Convert.ToString(kv.Value, CultureInfo.InvariantCulture) ?? "";
                rows.Add(row);
            }
            return rows;
        }

        // { "type": "picked", "values": [ "text" ] } -> the texts; a missing or older message gives an empty list.
        List<string> PickedValues(string json)
        {
            var texts = new List<string>();
            var message = serializer.DeserializeObject(json) as Dictionary<string, object>;
            object value;
            if (message == null || !message.TryGetValue("values", out value)) return texts;
            foreach (var item in value as object[] ?? new object[0])
                if (item != null) texts.Add(Convert.ToString(item, CultureInfo.InvariantCulture) ?? "");
            return texts;
        }

        // Rows of the workbook's "Ayarlar" sheet (its used range); null when there is no such sheet.
        internal static object[][] SettingsRows(Excel.Workbook workbook)
        {
            var sheet = FindSheet(workbook, "Ayarlar");
            return sheet == null ? null : Values(sheet.UsedRange);
        }

        internal static bool HasSettingsSheet(Excel.Workbook workbook) => FindSheet(workbook, "Ayarlar") != null;

        // The "Sayfa" setting when a sheet of that name exists; null otherwise (then the active sheet is the data sheet).
        static string DataSheetName(Excel.Workbook workbook)
        {
            var name = Bridge.ReadSheetSetting(SettingsRows(workbook));
            return FindSheet(workbook, name) == null ? null : name;
        }

        // The worksheet whose name equals `name` in canon form, or null.
        static Excel.Worksheet FindSheet(Excel.Workbook workbook, string name)
        {
            if (string.IsNullOrEmpty(name)) return null;
            var want = Bridge.Canon(name);
            foreach (object item in workbook.Worksheets)
            {
                var sheet = item as Excel.Worksheet;
                if (sheet != null && Bridge.Canon(sheet.Name) == want) return sheet;
            }
            return null;
        }

        // `rows` x `columns` cells starting at (row, column), 1-based.
        static Excel.Range Block(Excel.Worksheet sheet, int row, int column, int rows, int columns)
        {
            object first = sheet.Cells[row, column];
            object last = sheet.Cells[row + rows - 1, column + columns - 1];
            return sheet.Range[first, last];
        }

        // Value2 of a range as rows of cells.  A single cell gives a scalar, not an array; error cells (#N/A, #DIV/0! ...)
        // arrive as Int32 codes and become "".
        static object[][] Values(Excel.Range range)
        {
            object value = range.Value2;
            var grid = value as object[,];
            if (grid == null) return new[] { new[] { Cell(value) } };
            int r0 = grid.GetLowerBound(0), r1 = grid.GetUpperBound(0), c0 = grid.GetLowerBound(1), c1 = grid.GetUpperBound(1);
            var rows = new object[r1 - r0 + 1][];
            for (int r = r0; r <= r1; r++)
            {
                var row = new object[c1 - c0 + 1];
                for (int c = c0; c <= c1; c++) row[c - c0] = Cell(grid[r, c]);
                rows[r - r0] = row;
            }
            return rows;
        }

        static object Cell(object value) => value is int ? "" : value;
    }
}
