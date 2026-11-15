// "Modelden getir" (E2: model attribute totals and lists into the selected rows) and "Eşleşmeyenleri bul" (E3: the rows of
// the data sheet with a value found in no model, as the report sheet Eşleşmeyenler).  Part of ExcelLink: the same pane,
// sheet cache and `selecting` flag.  DataPlan decides what to write; this file only reads and writes Excel.
// The page answers a request with "attributes" / "checked", or with a status only (failure) or "cancelled": nothing waits
// for an answer.  Only the request sent last is answered into the sheet; a newer request replaces it.
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace KTechAddons
{
    internal sealed partial class ExcelLink
    {
        const int HiddenChunk = 256;        // rows read as one EntireRow.Hidden block before a mixed block is halved
        const int ReportLinkLimit = 5000;   // report rows that get a hyperlink (one COM call each)
        const int ReportFirstLine = 6;      // report sheet: header lines in 1..4, the table from this row

        // A "fetch" or "check" sent to the page: which sheet it read, its version then, and the rows it sent.
        sealed class DataRequest
        {
            public int Id;
            public string WorkbookKey;
            public string SheetName;
            public string CacheKey;
            public int Version;
            public string UsedAddress;                         // the used range then (fetch): a moved range counts as a change
            public IList<string> Keys;                         // the key attribute list when it was sent
            public List<string> KeyOrder;                      // the key columns of the header, in sheet order (report)
            public Dictionary<int, Dictionary<string, string>> Rows;   // sheet row -> its key cells
        }

        DataRequest fetchRequest;   // the fetch whose "attributes" may write, null when none is open
        DataRequest checkRequest;   // the check whose "checked" may write the report
        int requestIds;

        void ForgetRequests()
        {
            fetchRequest = null;
            checkRequest = null;
        }

        // ---- E2: Modelden getir -----------------------------------------------------------------------------------------

        // The selected rows of the data sheet (visible ones only on a filtered sheet) with key values go to the page.
        // Never throws.
        public void Fetch()
        {
            try
            {
                string problem;
                var sheet = DataSheet(out problem);
                if (sheet == null)
                {
                    pane.ShowStatus(problem);
                    Log.Write("fetch skipped: " + problem);
                    return;
                }
                var selection = (object)app.Selection as Excel.Range;
                if (selection == null || SheetKey(selection.Worksheet) != SheetKey(sheet))
                {
                    pane.ShowStatus("Modelden getir: \"" + sheet.Name + "\" sayfasında satırları seçin");
                    Log.Write("fetch skipped: the selection is not on the data sheet");
                    return;
                }
                // Never the whole used range: the header row, then only the key cells of the selected visible rows.
                var used = sheet.UsedRange;
                int usedRow = used.Row, usedColumn = used.Column, usedRows = used.Rows.Count, lastRow = usedRow + usedRows - 1;
                string address = used.Address;
                var keys = KeyAttributes.Current;
                var header = Values(Block(sheet, usedRow, usedColumn, 1, used.Columns.Count))[0];
                if (!Bridge.HasKeyColumn(header, keys))
                {
                    NoKeyColumn(keys);
                    return;
                }

                var areas = new List<RowSpan>();
                foreach (object item in selection.Areas)
                {
                    var area = item as Excel.Range;
                    if (area != null) areas.Add(new RowSpan { First = area.Row, Count = area.Rows.Count });
                }
                var hidden = Filtered(sheet) ? HiddenRowsIn(sheet, areas, usedRow, lastRow) : new HashSet<int>();
                var selectedRows = DataPlan.SelectedRows(areas, hidden, usedRow, lastRow);
                var selected = new HashSet<int>(selectedRows);
                var keyColumns = Bridge.KeyColumns(header, keys).Select(c => c.Index).ToList();
                var watch = Stopwatch.StartNew();
                int reads;
                var cells = ReadRows(sheet, usedRow, usedColumn, header, selectedRows, keyColumns, out reads);
                var keyed = DataPlan.KeyedRows(cells, usedRow, keys, null, keyColumns).Where(k => selected.Contains(k.Row)).ToList();
                Log.Write("fetch: " + selected.Count + " rows read in " + keyColumns.Count + " key columns, " + reads + " reads, "
                    + watch.ElapsedMilliseconds + " ms (sheet " + usedRows + " rows)");
                if (keyed.Count == 0)
                {
                    pane.ShowStatus("Seçili satırlarda anahtar değeri yok");
                    Log.Write("fetch skipped: no selected rows with key values (" + selected.Count + " selected, " + hidden.Count + " hidden)");
                    return;
                }
                // At most ReverseMaxRows rows go to the page: the rows that will be sent count, not the sheet.
                var tooMany = DataPlan.SentRowsLimit(keyed.Count, ReverseMaxRows, true);
                if (tooMany != null)
                {
                    pane.ShowStatus(tooMany);
                    Log.Write("fetch skipped: " + keyed.Count + " rows to send, at most " + ReverseMaxRows);
                    return;
                }

                var request = NewRequest(sheet, header, keys, keyed);
                request.UsedAddress = address;
                fetchRequest = request;
                pane.Post(new Dictionary<string, object>
                {
                    { "type", "fetch" },
                    { "rows", keyed.Select(k => new Dictionary<string, object> { { "row", k.Row }, { "keys", k.Keys } }).ToList() },
                });
                pane.ShowStatus(keyed.Count + " satır gönderildi");
                Log.Write("fetch #" + request.Id + " " + keyed.Count + " rows (" + hidden.Count + " hidden left out), version " + request.Version);
            }
            catch (Exception ex)
            {
                Log.Write("fetch error " + ex.Message + " [" + ex.GetType().FullName + "]");
                pane.ShowStatus("Modelden getirilemedi: " + ex.Message);
            }
        }

        // The page's "attributes" answer: plan the write on the sheet as it is now, ask, write.  Nothing is written when the
        // sheet changed since the fetch or when the answer does not belong to the fetch sent last.  Never throws.
        public void OnAttributes(string json)
        {
            var request = fetchRequest;
            fetchRequest = null;   // one answer per fetch
            try
            {
                if (request == null)
                {
                    Log.Write("attributes ignored: no fetch open");
                    return;
                }
                var answer = DataPlan.ParseAttributes(serializer.DeserializeObject(json) as Dictionary<string, object>);
                var rows = answer.Rows.Where(r => request.Rows.ContainsKey(r.Row)).ToList();
                int unmatched = answer.UnmatchedRows.Count(r => request.Rows.ContainsKey(r));
                if (rows.Count < answer.Rows.Count) Log.Write("attributes: " + (answer.Rows.Count - rows.Count) + " rows not in fetch #" + request.Id);
                if (answer.Names.Count == 0)
                {
                    pane.ShowStatus(unmatched > 0 ? unmatched + " satır modelde bulunamadı" : "Yazılacak değer yok.");
                    Log.Write("attributes #" + request.Id + ": no columns, " + unmatched + " rows unmatched");
                    return;
                }

                // SheetChange bumps the sheet's version whether or not its values are cached, and a moved used range is a
                // change too; then nothing is written.
                var sheet = ResolveSheet(request);
                Excel.Range used = sheet == null ? null : sheet.UsedRange;
                string address = used == null ? null : used.Address;
                if (sheet == null || cache.Version(request.CacheKey) != request.Version || address != request.UsedAddress)
                {
                    pane.ShowStatus("Sayfa değişti: Modelden getir'i yeniden çalıştırın.");
                    Log.Write("attributes #" + request.Id + " not written: the sheet changed (version " + request.Version + " -> "
                        + cache.Version(request.CacheKey) + ", used range " + request.UsedAddress + " -> " + address + ")");
                    return;
                }
                // The plan reads the header and, of the answered rows, only the cells of the existing columns it may write.
                int usedRow = used.Row, usedColumn = used.Column;
                var header = Values(Block(sheet, usedRow, usedColumn, 1, used.Columns.Count))[0];
                int valueReads;
                var cells = ReadRows(sheet, usedRow, usedColumn, header, rows.Select(r => r.Row),
                    DataPlan.WriteColumns(header, request.Keys, answer.Names), out valueReads);
                var plan = DataPlan.PlanWrite(cells, usedRow, request.Keys, answer.Names, rows);
                int stateReads = 0;
                if (plan.Cells > 0) plan = DataPlan.GuardFormulas(plan, CellStates(sheet, usedColumn, plan, out stateReads));
                if (plan.Cells == 0)
                {
                    pane.ShowStatus("Yazılacak değer yok." + (plan.FormulaSkipped > 0 ? " (" + DataPlan.FormulaText(plan.FormulaSkipped) + ")" : ""));
                    Log.Write("attributes #" + request.Id + ": nothing to write, " + plan.FormulaSkipped + " formula cells left out");
                    return;
                }
                Log.Write("attributes #" + request.Id + ": " + valueReads + " value reads, " + stateReads + " formula/error reads, "
                    + plan.FormulaSkipped + " formula cells left out");
                var choice = MessageBox.Show(DataPlan.WritePrompt(plan.Cells, plan.Overwrites, plan.FormulaSkipped), "Modelden getir",
                    MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2);
                if (choice != DialogResult.Yes)
                {
                    pane.ShowStatus("Modelden getirme iptal edildi.");
                    Log.Write("attributes #" + request.Id + ": the user declined " + plan.Cells + " cells, " + plan.Overwrites + " overwrites");
                    return;
                }
                var watch = Stopwatch.StartNew();
                int writes = WriteCells(sheet, usedRow, usedColumn, plan);
                pane.ShowStatus(DataPlan.FetchStatus(DataPlan.UpdatedRows(plan), unmatched, answer.Skipped, plan.FormulaSkipped));
                Log.Write("attributes #" + request.Id + " written: " + plan.Cells + " cells (" + plan.Overwrites + " overwrites) in "
                    + plan.Columns.Count + " columns, " + writes + " writes, " + watch.ElapsedMilliseconds + " ms");
            }
            catch (Exception ex)
            {
                Log.Write("attributes error " + ex.Message + " [" + ex.GetType().FullName + "]");
                pane.ShowStatus("Değerler yazılamadı: " + ex.Message);
            }
        }

        // New headers first, then one Value2 array per run of consecutive rows per column.  Values only: the cells'
        // formatting stays.  Returns the number of range writes.
        int WriteCells(Excel.Worksheet sheet, int usedRow, int usedColumn, WritePlan plan)
        {
            bool screen = app.ScreenUpdating, wasSelecting = selecting;
            int writes = 0;
            selecting = true;
            app.ScreenUpdating = false;
            try
            {
                foreach (var col in plan.Columns)
                {
                    int column = usedColumn + col.Column;
                    if (col.IsNew)
                    {
                        var head = Block(sheet, usedRow, column, 1, 1);
                        object headFormat = head.NumberFormat;
                        head.Value2 = DataPlan.TextFor(col.Header, DataPlan.IsTextFormat(headFormat));
                        writes++;
                    }
                    foreach (var run in DataPlan.WriteRuns(col.Cells))
                    {
                        var range = Block(sheet, run.FirstRow, column, run.Values.Length, 1);
                        // Text-formatted cells keep text as it is; an apostrophe there would be stored literally (R10).
                        bool textFormat = false;
                        if (run.Values.Any(v => v is string))
                        {
                            object format = range.NumberFormat;   // null when the run's formats differ
                            textFormat = DataPlan.IsTextFormat(format);
                        }
                        var grid = new object[run.Values.Length, 1];
                        for (int i = 0; i < run.Values.Length; i++)
                        {
                            var text = run.Values[i] as string;
                            grid[i, 0] = text != null ? DataPlan.TextFor(text, textFormat) : run.Values[i];
                        }
                        range.Value2 = grid;
                        writes++;
                    }
                }
            }
            finally
            {
                app.ScreenUpdating = screen;
                selecting = wasSelecting;
            }
            return writes;
        }

        // Formula and error cells among the planned cells of the existing columns, read once per run of consecutive rows:
        // HasFormula first (true / false / null when mixed), the formulas only for a mixed run; the live Value2 (errors
        // arrive as Int32 codes, which the values read show as empty: DataPlan.LiveState) only for a run with a cell the
        // values read show as empty.  New columns lie right of the used range, where every cell is empty.  The
        // answer is state(column, row) for DataPlan.GuardFormulas.
        static Func<int, int, CellState> CellStates(Excel.Worksheet sheet, int usedColumn, WritePlan plan, out int reads)
        {
            var states = new Dictionary<long, CellState>();
            reads = 0;
            foreach (var col in plan.Columns)
            {
                if (col.IsNew) continue;
                var filled = new Dictionary<int, bool>();
                foreach (var c in col.Cells) filled[c.Row] = c.Filled;
                foreach (var run in DataPlan.WriteRuns(col.Cells))
                {
                    int n = run.Values.Length;
                    var range = Block(sheet, run.FirstRow, usedColumn + col.Column, n, 1);
                    object has = range.HasFormula;
                    reads++;
                    var formula = new bool[n];
                    if (has is bool)
                    {
                        if ((bool)has) for (int i = 0; i < n; i++) formula[i] = true;
                    }
                    else
                    {
                        object formulaGrid = range.Formula;
                        var formulas = DataPlan.ColumnCells(formulaGrid, n);
                        reads++;
                        for (int i = 0; i < n; i++) formula[i] = DataPlan.IsFormula(formulas[i]);
                    }
                    object[] values = null;
                    bool needLive = false;
                    for (int i = 0; i < n; i++) if (!formula[i] && !filled[run.FirstRow + i]) needLive = true;
                    if (needLive)
                    {
                        object valueGrid = range.Value2;
                        values = DataPlan.ColumnCells(valueGrid, n);
                        reads++;
                    }
                    for (int i = 0; i < n; i++)
                    {
                        var st = DataPlan.LiveState(formula[i], values == null ? null : values[i]);
                        if (st.Formula || st.Error || st.Filled) states[StateKey(col.Column, run.FirstRow + i)] = st;
                    }
                }
            }
            return (column, row) =>
            {
                CellState st;
                return states.TryGetValue(StateKey(column, row), out st) ? st : default(CellState);
            };
        }

        static long StateKey(int column, int row) => ((long)column << 32) | (uint)row;

        // A sheet filter (or a table's) is on: then hidden rows are not selected rows.  Rows hidden by hand still count.
        static bool Filtered(Excel.Worksheet sheet)
        {
            if (sheet.FilterMode) return true;
            try
            {
                foreach (object item in sheet.ListObjects)
                {
                    var table = item as Excel.ListObject;
                    var filter = table == null ? null : table.AutoFilter;
                    if (filter != null && filter.FilterMode) return true;
                }
            }
            catch (Exception ex)
            {
                Log.Write("table filter check failed " + ex.Message);
            }
            return false;
        }

        // Hidden rows inside the areas, cut to the data rows (below the header, up to the last used row).
        static HashSet<int> HiddenRowsIn(Excel.Worksheet sheet, IList<RowSpan> areas, int headerRow, int lastRow)
        {
            var hidden = new HashSet<int>();
            foreach (var a in areas)
            {
                long from = Math.Max((long)a.First, (long)headerRow + 1), to = Math.Min((long)a.First + a.Count - 1, lastRow);
                if (to < from) continue;
                var part = DataPlan.HiddenRows((int)from, (int)(to - from + 1), HiddenChunk, (row, rows) => RowsHidden(sheet, row, rows));
                hidden.UnionWith(part);
            }
            return hidden;
        }

        // EntireRow.Hidden of `rows` sheet rows from `row`: true (all hidden), false (none) or null (mixed), the answer
        // DataPlan.HiddenRows and DataPlan.FirstSelectedRows read.  Used by Modelden getir, the colouring and the selection (Send).
        static bool? RowsHidden(Excel.Worksheet sheet, int row, int rows)
        {
            object h = Block(sheet, row, 1, rows, 1).EntireRow.Hidden;
            return h is bool ? (bool?)(bool)h : null;
        }

        // ---- E3: Eşleşmeyenleri bul -------------------------------------------------------------------------------------

        // Every row of the data sheet with key values goes to the page, which looks the values up without loading models.
        // Never throws.
        public void Check()
        {
            try
            {
                string problem;
                var sheet = DataSheet(out problem);
                if (sheet == null)
                {
                    pane.ShowStatus(problem);
                    Log.Write("check skipped: " + problem);
                    return;
                }
                var used = sheet.UsedRange;
                int usedRows = used.Rows.Count;
                if (usedRows > ReverseMaxRows)
                {
                    pane.ShowStatus("Sayfa çok büyük, denetlenmedi (en çok " + ReverseMaxRows + " satır)");
                    Log.Write("check skipped: sheet has " + usedRows + " rows");
                    return;
                }
                var cells = UsedValues(sheet, used);
                var keys = KeyAttributes.Current;
                var header = cells.Length > 0 ? cells[0] : new object[0];
                if (!Bridge.HasKeyColumn(header, keys))
                {
                    NoKeyColumn(keys);
                    return;
                }
                var keyed = DataPlan.KeyedRows(cells, used.Row, keys);
                if (keyed.Count == 0)
                {
                    pane.ShowStatus("Anahtar değeri olan satır yok");
                    Log.Write("check skipped: no rows with key values");
                    return;
                }
                var request = NewRequest(sheet, header, keys, keyed);
                checkRequest = request;
                pane.Post(new Dictionary<string, object>
                {
                    { "type", "check" },
                    { "rows", keyed.Select(k => new Dictionary<string, object> { { "row", k.Row }, { "keys", k.Keys } }).ToList() },
                });
                pane.ShowStatus(keyed.Count + " satır denetleniyor...");
                Log.Write("check #" + request.Id + " " + keyed.Count + " rows");
            }
            catch (Exception ex)
            {
                Log.Write("check error " + ex.Message + " [" + ex.GetType().FullName + "]");
                pane.ShowStatus("Denetlenemedi: " + ex.Message);
            }
        }

        // The page's "checked" answer: the report sheet Eşleşmeyenler is (re)created after the data sheet and shown.  The
        // data sheet is not touched.  Never throws.
        public void OnChecked(string json)
        {
            var request = checkRequest;
            checkRequest = null;
            try
            {
                if (request == null)
                {
                    Log.Write("checked ignored: no check open");
                    return;
                }
                var answer = DataPlan.ParseChecked(serializer.DeserializeObject(json) as Dictionary<string, object>);
                var rows = new List<ReportRow>();
                foreach (var r in answer.Rows)
                {
                    Dictionary<string, string> rowKeys;
                    if (!request.Rows.TryGetValue(r.Row, out rowKeys)) continue;
                    r.Keys = rowKeys;
                    rows.Add(r);
                }
                int total = answer.Total > 0 ? answer.Total : request.Rows.Count;
                var data = ResolveSheet(request);
                if (data == null)
                {
                    pane.ShowStatus("Veri sayfası bulunamadı: Eşleşmeyenleri bul'u yeniden çalıştırın.");
                    Log.Write("checked #" + request.Id + ": sheet " + request.SheetName + " is gone");
                    return;
                }
                var watch = Stopwatch.StartNew();
                int links = WriteReport(data, request, rows, total);
                var status = rows.Count + " satır eşleşmedi";
                if (links < rows.Count) status += " (ilk " + links + " satıra bağlantı eklendi)";
                pane.ShowStatus(status);
                Log.Write("checked #" + request.Id + ": " + rows.Count + " / " + total + " rows unmatched, report written in "
                    + watch.ElapsedMilliseconds + " ms");
            }
            catch (Exception ex)
            {
                Log.Write("checked error " + ex.Message + " [" + ex.GetType().FullName + "]");
                pane.ShowStatus("Rapor sayfası yazılamadı: " + ex.Message);
            }
        }

        // Deletes the old report sheet and writes a new one right after the data sheet: header lines, a column header row
        // and one line per row, the row number linking to that row of the data sheet.  Returns the number of links.
        int WriteReport(Excel.Worksheet data, DataRequest request, List<ReportRow> rows, int total)
        {
            var workbook = (object)data.Parent as Excel.Workbook;
            bool screen = app.ScreenUpdating, alerts = app.DisplayAlerts, wasSelecting = selecting;
            int links = 0;
            selecting = true;
            app.ScreenUpdating = false;
            try
            {
                var old = FindSheet(workbook, Bridge.ReportSheetName);
                if (old != null)
                {
                    app.DisplayAlerts = false;   // no "the sheet will be deleted" question
                    old.Delete();
                    app.DisplayAlerts = alerts;
                }
                object added = workbook.Worksheets.Add(Type.Missing, data, 1, Type.Missing);
                var report = (Excel.Worksheet)added;
                report.Name = Bridge.ReportSheetName;

                var head = DataPlan.ReportHeader(DateTime.Now, data.Name, rows.Count, total);
                var headGrid = new object[head.Length, 1];
                for (int i = 0; i < head.Length; i++) headGrid[i, 0] = DataPlan.ExcelText(head[i]);
                Block(report, 1, 1, head.Length, 1).Value2 = headGrid;

                if (rows.Count == 0)
                {
                    Block(report, ReportFirstLine, 1, 1, 1).Value2 = "Eşleşmeyen satır yok.";
                }
                else
                {
                    int width = request.KeyOrder.Count + 2;
                    var grid = new object[rows.Count + 1, width];
                    grid[0, 0] = "Satır";
                    for (int k = 0; k < request.KeyOrder.Count; k++) grid[0, k + 1] = DataPlan.ExcelText(request.KeyOrder[k]);
                    grid[0, width - 1] = "Bulunamayan";
                    for (int i = 0; i < rows.Count; i++)
                    {
                        var line = DataPlan.ReportLine(rows[i], request.KeyOrder);
                        for (int c = 0; c < width; c++)
                        {
                            var text = line[c] as string;
                            grid[i + 1, c] = text != null ? DataPlan.ExcelText(text) : line[c];
                        }
                    }
                    var table = Block(report, ReportFirstLine, 1, rows.Count + 1, width);
                    table.Value2 = grid;
                    Block(report, ReportFirstLine, 1, 1, width).Font.Bold = true;   // the report sheet's own formatting only
                    table.Columns.AutoFit();                                       // the table only: the note in A4 is long
                    foreach (var r in rows.Take(ReportLinkLimit))
                    {
                        var anchor = Block(report, ReportFirstLine + 1 + links, 1, 1, 1);
                        report.Hyperlinks.Add(anchor, "", DataPlan.SheetLink(data.Name, r.Row), Type.Missing, r.Row.ToString());
                        links++;
                    }
                }
                ((Excel._Worksheet)report).Activate();
            }
            finally
            {
                app.DisplayAlerts = alerts;
                app.ScreenUpdating = screen;
                selecting = wasSelecting;
            }
            return links;
        }

        // ---- shared -----------------------------------------------------------------------------------------------------

        DataRequest NewRequest(Excel.Worksheet sheet, object[] header, IList<string> keys, List<KeyedRow> keyed)
        {
            var workbook = (object)sheet.Parent as Excel.Workbook;
            var key = SheetKey(sheet);
            return new DataRequest
            {
                Id = ++requestIds,
                WorkbookKey = workbook == null ? "" : AddIn.WorkbookKey(workbook),
                SheetName = sheet.Name,
                CacheKey = key,
                Version = cache.Version(key),
                Keys = keys.ToList(),
                KeyOrder = Bridge.KeyColumns(header, keys).Select(c => c.Key).ToList(),
                Rows = keyed.ToDictionary(k => k.Row, k => k.Keys),
            };
        }

        // The request's sheet in an open workbook (same workbook key, same sheet name), or null when it is gone or renamed.
        Excel.Worksheet ResolveSheet(DataRequest request)
        {
            foreach (object wbItem in app.Workbooks)
            {
                var workbook = wbItem as Excel.Workbook;
                if (workbook == null || !string.Equals(AddIn.WorkbookKey(workbook), request.WorkbookKey, StringComparison.OrdinalIgnoreCase))
                    continue;
                foreach (object item in workbook.Worksheets)
                {
                    var sheet = item as Excel.Worksheet;
                    if (sheet != null && sheet.Name == request.SheetName) return sheet;
                }
            }
            return null;
        }
    }
}
