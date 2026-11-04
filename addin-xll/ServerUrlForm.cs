// Modal dialog that asks for the viewer server address and accepts only Settings.IsValidServerUrl addresses.
using System;
using System.Drawing;
using System.Windows.Forms;
using ExcelDna.Integration;

namespace XktAddin
{
    internal sealed class ServerUrlForm : Form
    {
        readonly TextBox urlBox = new TextBox();
        readonly Label errorLabel = new Label();

        public string Url { get; private set; }

        // Shows the dialog over the Excel window; returns the entered address, or null when cancelled.
        public static string Ask(string current)
        {
            using (var form = new ServerUrlForm(current))
            {
                return form.ShowDialog(new ExcelWindow()) == DialogResult.OK ? form.Url : null;
            }
        }

        ServerUrlForm(string current)
        {
            AutoScaleDimensions = new SizeF(96F, 96F);
            AutoScaleMode = AutoScaleMode.Dpi;
            Text = "Sunucu adresi";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(460, 132);

            var prompt = new Label { Text = "Görüntüleyici sunucusunun adresi:", AutoSize = true, Location = new Point(12, 12) };
            urlBox.Location = new Point(12, 34);
            urlBox.Width = 436;
            urlBox.Text = current ?? "";
            errorLabel.Location = new Point(12, 62);
            errorLabel.Size = new Size(436, 30);
            errorLabel.ForeColor = Color.Firebrick;

            var ok = new Button { Text = "Tamam", Location = new Point(292, 96), Size = new Size(75, 26) };
            var cancel = new Button { Text = "İptal", Location = new Point(373, 96), Size = new Size(75, 26), DialogResult = DialogResult.Cancel };
            ok.Click += OnOk;
            AcceptButton = ok;
            CancelButton = cancel;

            Controls.AddRange(new Control[] { prompt, urlBox, errorLabel, ok, cancel });
        }

        void OnOk(object sender, EventArgs e)
        {
            var text = urlBox.Text.Trim();
            if (text.Length == 0)
            {
                errorLabel.Text = "Sunucu adresi girin.";
                return;
            }
            if (!Settings.IsValidServerUrl(text))
            {
                errorLabel.Text = "Adres https:// ile (veya http://localhost) başlamalı.";
                return;
            }
            Url = text;
            DialogResult = DialogResult.OK;
        }

        // Owner wrapper so the dialog stays on top of Excel's main window.
        sealed class ExcelWindow : IWin32Window
        {
            public IntPtr Handle => ExcelDnaUtil.WindowHandle;
        }
    }
}
