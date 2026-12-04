using System;
using System.ComponentModel;
using System.Linq;
using System.Windows.Forms;
using OutdoorAds.AddIn.Core;
using OutdoorAds.AddIn.Costing;

namespace OutdoorAds.AddIn.UI
{
    /// <summary>Edit materials, prices and exchange rates. Saves to %AppData%\OutdoorAds\catalog.json.</summary>
    public class CatalogEditorForm : Form
    {
        private readonly CatalogData _cat;
        private readonly BindingList<MaterialItem> _items;
        private readonly DataGridView _grid = new DataGridView { Dock = DockStyle.Fill, AutoGenerateColumns = false };
        private readonly TextBox _filter = new TextBox { Width = 160 };
        private readonly NumericUpDown _usd = new NumericUpDown { DecimalPlaces = 4, Maximum = 100000, Minimum = 0, Width = 80 };
        private readonly NumericUpDown _try = new NumericUpDown { DecimalPlaces = 4, Maximum = 100000, Minimum = 0, Width = 80 };

        public CatalogEditorForm(CatalogData cat)
        {
            _cat = cat;
            _items = new BindingList<MaterialItem>(cat.Materials);
            Text = "Outdoor Ads - Catalog editor"; Width = 1100; Height = 650;

            AddText("Code", "Code", 110); AddText("Name", "Name", 300); AddText("Category", "Category", 90);
            _grid.Columns.Add(new DataGridViewComboBoxColumn
            {
                HeaderText = "Unit", DataPropertyName = "Unit", Width = 80,
                DataSource = Enum.GetValues(typeof(PriceUnit))
            });
            AddText("Price (EUR)", "PriceEur", 90); AddText("Thick mm", "ThicknessMm", 70); AddText("Notes", "Notes", 220);
            _grid.DataSource = _items;
            _grid.DataError += (s, e) => e.ThrowException = false;

            _usd.Value = (decimal)(cat.Rates.ContainsKey("USD") ? cat.Rates["USD"] : 1);
            _try.Value = (decimal)(cat.Rates.ContainsKey("TRY") ? cat.Rates["TRY"] : 1);

            var top = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 36 };
            top.Controls.AddRange(new Control[] {
                new Label { Text = "Search", AutoSize = true, Margin = new Padding(6, 8, 0, 0) }, _filter,
                new Label { Text = "1 EUR = USD", AutoSize = true, Margin = new Padding(12, 8, 0, 0) }, _usd,
                new Label { Text = "TRY", AutoSize = true, Margin = new Padding(6, 8, 0, 0) }, _try });
            _filter.TextChanged += (s, e) => ApplyFilter();

            var bottom = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 40 };
            var add = new Button { Text = "Add item", Width = 90 };
            var del = new Button { Text = "Delete selected", Width = 120 };
            var save = new Button { Text = "Save", Width = 90 };
            add.Click += (s, e) => _items.Add(new MaterialItem { Code = "NEW-" + (_items.Count + 1), Name = "New item", Category = "Custom", Unit = PriceUnit.Piece });
            del.Click += (s, e) =>
            {
                foreach (var row in _grid.SelectedRows.Cast<DataGridViewRow>().ToList())
                    if (row.DataBoundItem is MaterialItem m) _items.Remove(m);
            };
            save.Click += (s, e) => Save();
            bottom.Controls.AddRange(new Control[] { add, del, save });
            Controls.Add(_grid); Controls.Add(top); Controls.Add(bottom);
        }

        private void AddText(string header, string prop, int w) =>
            _grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = header, DataPropertyName = prop, Width = w });

        private void ApplyFilter()
        {
            string f = _filter.Text.Trim().ToLowerInvariant();
            foreach (DataGridViewRow r in _grid.Rows)
            {
                var m = r.DataBoundItem as MaterialItem;
                bool vis = f.Length == 0 || (m != null && ((m.Code ?? "") + " " + (m.Name ?? "") + " " + (m.Category ?? "")).ToLowerInvariant().Contains(f));
                if (r.Visible != vis)
                {
                    _grid.CurrencyManager.SuspendBinding();
                    r.Visible = vis;
                    _grid.CurrencyManager.ResumeBinding();
                }
            }
        }

        private void Save()
        {
            var dup = _items.GroupBy(m => (m.Code ?? "").ToUpperInvariant()).FirstOrDefault(g => g.Count() > 1 || g.Key.Length == 0);
            if (dup != null) { MessageBox.Show("Codes must be unique and not empty: '" + dup.Key + "'"); return; }
            _cat.Rates["EUR"] = 1.0;
            _cat.Rates["USD"] = (double)_usd.Value;
            _cat.Rates["TRY"] = (double)_try.Value;
            CatalogStore.Save(_cat);
            MessageBox.Show("Saved to " + CatalogStore.UserPath);
        }
    }
}
