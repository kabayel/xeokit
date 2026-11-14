// COM side of the add-in for one viewer pane: Excel selection -> "show" message, viewer "picked" rows -> Excel selection.
// Also reads the "Ayarlar" sheet (Sunucu, Sayfa).  The decisions live in Bridge; this class only moves values in and out.
// Excel raises its events on its main thread and SheetSelectionChange fires synchronously inside Select(), so a plain flag
// keeps our own selection from being sent back to the viewer.
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Web.Script.Serialization;
using Excel = Microsoft.Office.Interop.Excel;

namespace KTechAddons
{
    internal sealed class ExcelLink
    {
        const int RowLimit = 500;           // the server's /api/find limit
        const int ReverseMaxRows = 50000;   // bigger sheets: no reverse lookup
        const string SettingsSheetCanon = "AYARLAR";

        readonly Excel.Application app;
        readonly ViewerPane pane;
        readonly JavaScriptSerializer serializer = new JavaScriptSerializer { MaxJsonLength = int.MaxValue };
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

        // True when a "show" message was posted.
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

            var used = sh.UsedRange;
            int usedRow = used.Row, usedColumn = used.Column, usedRows = used.Rows.Count, columns = used.Columns.Count;
            // The first row of the used range is the header, so rows and header line up even when the data starts at C3.
            var window = Bridge.SelectionWindow(target.Row, target.Rows.Count, usedRow, usedRows, usedRow, RowLimit);
            if (window == null)
            {
                pane.ShowStatus("");
                Log.Write("show skipped: empty");
                return false;
            }
            var colWindow = Bridge.ColumnWindow(target.Column, target.Columns.Count, usedColumn, columns);
            if (colWindow == null)
            {
                pane.ShowStatus("");
                Log.Write("show skipped: empty");
                return false;
            }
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
            var win = window.Value;
            var rows = Values(Block(sh, win.Row, usedColumn, win.Count, columns));
            var found = Bridge.RowsFromRange(header, rows, keys);
            if (found.Count == 0)
            {
                pane.ShowStatus("");
                Log.Write("show skipped: empty");
                return false;
            }

            var json = serializer.Serialize(new Dictionary<string, object> { { "type", "show" }, { "rows", found } });
            lastShow = json;
            pane.PostShow(json);
            Log.Write("show " + found.Count + " rows");
            if (win.Capped)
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
            var cells = Values(used);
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
