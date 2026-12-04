using System.Windows.Forms;
using OutdoorAds.AddIn.Core;

namespace OutdoorAds.AddIn.UI
{
    /// <summary>Pick a standard part name from the advertising part-name archive (family -> name).</summary>
    public class PartNamePickerForm : Form
    {
        private readonly ListBox _families = new ListBox { Dock = DockStyle.Left, Width = 180 };
        private readonly ListBox _names = new ListBox { Dock = DockStyle.Fill };
        private readonly TextBox _custom = new TextBox { Dock = DockStyle.Bottom };
        private readonly CatalogData _cat;

        public string SelectedName { get; private set; }

        public PartNamePickerForm(CatalogData cat)
        {
            _cat = cat;
            Text = "Part name archive"; Width = 520; Height = 380;
            foreach (var f in cat.PartNameArchive) _families.Items.Add(f.Family);
            _families.SelectedIndexChanged += (s, e) =>
            {
                _names.Items.Clear();
                int i = _families.SelectedIndex;
                if (i >= 0) foreach (var n in _cat.PartNameArchive[i].Names) _names.Items.Add(n);
            };
            var ok = new Button { Text = "Use name", Dock = DockStyle.Bottom, Height = 32 };
            ok.Click += (s, e) =>
            {
                int fi = _families.SelectedIndex;
                string prefix = fi >= 0 ? _cat.PartNameArchive[fi].Family + " - " : "";
                if (_custom.Text.Trim().Length > 0) SelectedName = _custom.Text.Trim();
                else if (_names.SelectedItem != null) SelectedName = prefix + _names.SelectedItem;
                else return;
                DialogResult = DialogResult.OK;
            };
            _names.DoubleClick += (s, e) => ok.PerformClick();
            Controls.Add(_names); Controls.Add(_families); Controls.Add(_custom); Controls.Add(ok);
            if (_families.Items.Count > 0) _families.SelectedIndex = 0;
        }
    }
}
