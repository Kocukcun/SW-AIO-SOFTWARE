using System.Drawing;
using System.Windows.Forms;

namespace OutdoorAds.AddIn.Licensing
{
    /// <summary>Shows machine ID and license status; accepts a pasted license key.</summary>
    public class LicenseForm : Form
    {
        private readonly TextBox _key = new TextBox { Multiline = true, Dock = DockStyle.Fill, ScrollBars = ScrollBars.Vertical };
        private readonly Label _status = new Label { AutoSize = true };

        public LicenseForm()
        {
            Text = "Outdoor Ads - License"; Width = 560; Height = 360;
            var top = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 90, FlowDirection = FlowDirection.TopDown, Padding = new Padding(8) };
            var id = new TextBox { Text = MachineId.Get(), ReadOnly = true, Width = 300 };
            top.Controls.Add(new Label { Text = "Your machine ID (send this to the vendor):", AutoSize = true });
            top.Controls.Add(id);
            top.Controls.Add(_status);
            var bottom = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 40 };
            var ok = new Button { Text = "Activate", Width = 100 };
            var close = new Button { Text = "Close", Width = 80 };
            ok.Click += (s, e) =>
            {
                var st = LicenseManager.Activate(_key.Text);
                _status.Text = st.Message;
                _status.ForeColor = st.IsUsable ? Color.DarkGreen : Color.Firebrick;
            };
            close.Click += (s, e) => Close();
            bottom.Controls.Add(ok); bottom.Controls.Add(close);
            Controls.Add(_key); Controls.Add(top); Controls.Add(bottom);
            var cur = LicenseManager.Check();
            _status.Text = cur.Message;
            _status.ForeColor = cur.IsUsable ? Color.DarkGreen : Color.Firebrick;
        }
    }
}
