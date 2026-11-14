// Ribbon tab "Model": show/hide the viewer pane, set the server address, show the add-in version.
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
      </tab>
    </tabs>
  </ribbon>
</customUI>";
        }

        public void OnShow(IRibbonControl c)
        {
            AddIn.PaneHost.Toggle();
        }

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
