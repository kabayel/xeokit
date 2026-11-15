// Ribbon tab "Model": show/hide the viewer pane, set the server address, show the add-in version, and the "Model verisi"
// group (colour the selected or all rows by the selected columns, uncolour, fetch, unmatched rows, clear the selection,
// key columns).
using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using ExcelDna.Integration.CustomUI;

namespace KTechAddons
{
    [ComVisible(true)]
    public class Ribbon : ExcelRibbon
    {
        public override string GetCustomUI(string RibbonID)
        {
            return @"<customUI xmlns=""http://schemas.microsoft.com/office/2009/07/customui"">
  <ribbon>
    <tabs>
      <tab id=""tabModel"" label=""Model"">
        <group id=""grpViewer"" label=""Model Görüntüleyici"">
          <button id=""btnShow"" label=""Modelde göster"" size=""large"" imageMso=""ZoomToSelection"" onAction=""OnShow"" />
          <button id=""btnServer"" label=""Sunucu adresi…"" size=""large"" imageMso=""HyperlinkInsert"" onAction=""OnServer"" />
          <button id=""btnAbout"" label=""Sürüm"" size=""large"" imageMso=""Info"" onAction=""OnAbout"" />
        </group>
        <group id=""grpData"" label=""Model verisi"">
          <button id=""btnColorizeSel"" label=""Seçilenleri renklendir"" size=""large"" imageMso=""FormatPainter"" onAction=""OnColorizeSelected"" />
          <button id=""btnColorizeAll"" label=""Tümünü renklendir"" size=""large"" imageMso=""CellFillColorPicker"" onAction=""OnColorizeAll"" />
          <button id=""btnUncolor"" label=""Renkleri kaldır"" size=""large"" imageMso=""ClearFormats"" onAction=""OnUncolor"" />
          <button id=""btnFetch"" label=""Modelden getir"" size=""large"" imageMso=""Refresh"" onAction=""OnFetch"" />
          <button id=""btnCheck"" label=""Eşleşmeyenleri bul"" size=""large"" imageMso=""FindDialog"" onAction=""OnCheck"" />
          <button id=""btnClear"" label=""Seçimi temizle"" size=""large"" imageMso=""ClearAll"" onAction=""OnClear"" />
          <button id=""btnKeys"" label=""Anahtar sütunlar"" size=""large"" imageMso=""PropertySheet"" onAction=""OnKeys"" />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";
        }

        public void OnShow(IRibbonControl c)
        {
            AddIn.PaneHost.Toggle();
        }

        // The data buttons open the pane when needed and run once the page is ready (AddIn.RunOnPage).
        // Both colour by the selected columns: the selected visible rows, or every (visible) row of the data sheet.
        public void OnColorizeSelected(IRibbonControl c) => AddIn.RunOnPage("colorize", link => link.ColorizeSelected());

        public void OnColorizeAll(IRibbonControl c) => AddIn.RunOnPage("colorize", link => link.ColorizeAll());

        public void OnUncolor(IRibbonControl c) => AddIn.RunOnPage("colorize", link => link.Uncolor());

        public void OnFetch(IRibbonControl c) => AddIn.RunOnPage("fetch", link => link.Fetch());

        public void OnCheck(IRibbonControl c) => AddIn.RunOnPage("check", link => link.Check());

        public void OnClear(IRibbonControl c) => AddIn.RunOnPage("clear", link => link.ClearSelection());

        // The key list needs no page feature; the list is the page's (or the server's) once the page is ready.
        public void OnKeys(IRibbonControl c) => AddIn.RunOnPage(null, link => link.ShowKeyColumns());

        public void OnAbout(IRibbonControl c)
        {
            MessageBox.Show("K-Tech_addons " + AddIn.Version + "\nSunucu: " + (Settings.ServerUrl ?? "(girilmemiş)"),
                "K-Tech_addons", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        public void OnServer(IRibbonControl c)
        {
            try
            {
                var url = ServerUrlForm.Ask(Settings.ServerUrl);
                if (url == null) return;
                Settings.ServerUrl = url;
                Log.Write("server url set " + url);
                AddIn.PaneHost.ServerUrlChanged(url);
            }
            catch (Exception ex)
            {
                Log.Write("ribbon error " + ex);
                MessageBox.Show("Sunucu adresi kaydedilemedi: " + ex.Message, "Model Görüntüleyici",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}
