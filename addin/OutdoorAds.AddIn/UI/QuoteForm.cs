using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using OutdoorAds.AddIn.Core;
using OutdoorAds.AddIn.Costing;
using OutdoorAds.AddIn.Quote;

namespace OutdoorAds.AddIn.UI
{
    /// <summary>Minimal WinForms dialog: edit BOM rows, pick currency/markup, export Excel + PDF.</summary>
    public class QuoteForm : Form
    {
        private readonly CatalogData _cat;
        private readonly CostEngine _engine;
        private readonly BindingList<BomLine> _bom;
        private readonly DataGridView _grid = new DataGridView { Dock = DockStyle.Fill, AllowUserToAddRows = false };
        private readonly ComboBox _cur = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 70 };
        private readonly NumericUpDown _waste = new NumericUpDown { Value = 10, Width = 60 };
        private readonly NumericUpDown _markup = new NumericUpDown { Value = 30, Width = 60 };
        private readonly NumericUpDown _vat = new NumericUpDown { Value = 20, Width = 60 };
        private readonly TextBox _company = new TextBox { Text = "Your Company", Width = 140 };
        private readonly TextBox _customer = new TextBox { Width = 140 };
        private readonly TextBox _project = new TextBox { Width = 140 };
        private readonly Label _total = new Label { AutoSize = true, Font = new System.Drawing.Font("Segoe UI", 11, System.Drawing.FontStyle.Bold) };
        private readonly string _outDir;

        public QuoteForm(CatalogData cat, List<BomLine> bom, string outDir)
        {
            _cat = cat; _engine = new CostEngine(cat); _bom = new BindingList<BomLine>(bom); _outDir = outDir;
            Text = "Outdoor Ads - BOM & Quote"; Width = 1000; Height = 600;
            _cur.DataSource = Enum.GetValues(typeof(Currency));

            var codeCol = new DataGridViewComboBoxColumn
            {
                HeaderText = "Catalog item", DataPropertyName = "MaterialCode", Width = 300,
                DataSource = _cat.Materials.OrderBy(m => m.Category).ThenBy(m => m.Name).ToList(),
                ValueMember = "Code", DisplayMember = "Name"
            };
            _grid.AutoGenerateColumns = false;
            _grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Part", DataPropertyName = "PartName", Width = 160 });
            _grid.Columns.Add(codeCol);
            var cols = new[] { new[] { "Qty", "Quantity" }, new[] { "Length mm", "LengthMm" }, new[] { "Width mm", "WidthMm" },
                new[] { "Thick mm", "ThicknessMm" }, new[] { "Manual amt", "ManualAmount" } };
            foreach (var c in cols)
                _grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = c[0], DataPropertyName = c[1], Width = 80 });
            _grid.DataSource = _bom;
            _grid.DataError += (s, e) => e.ThrowException = false;

            var top = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 62, WrapContents = true };
            top.Controls.AddRange(new Control[] {
                new Label { Text = "Company", AutoSize = true }, _company,
                new Label { Text = "Customer", AutoSize = true }, _customer,
                new Label { Text = "Project", AutoSize = true }, _project,
                new Label { Text = "Currency", AutoSize = true }, _cur,
                new Label { Text = "Waste %", AutoSize = true }, _waste,
                new Label { Text = "Markup %", AutoSize = true }, _markup,
                new Label { Text = "VAT %", AutoSize = true }, _vat });
            var bottom = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 40 };
            var addRow = new Button { Text = "Add row", Width = 80 };
            var calc = new Button { Text = "Calculate", Width = 90 };
            var export = new Button { Text = "Export Excel + PDF", Width = 140 };
            var pickName = new Button { Text = "Pick part name...", Width = 120 };
            var catalog = new Button { Text = "Catalog...", Width = 80 };
            pickName.Click += (s, e) =>
            {
                if (_grid.CurrentRow == null || !(_grid.CurrentRow.DataBoundItem is BomLine line)) return;
                using (var dlg = new PartNamePickerForm(_cat))
                    if (dlg.ShowDialog(this) == DialogResult.OK) { line.PartName = dlg.SelectedName; _grid.Refresh(); }
            };
            catalog.Click += (s, e) => { using (var dlg = new CatalogEditorForm(_cat)) dlg.ShowDialog(this); _grid.Refresh(); };
            addRow.Click += (s, e) => _bom.Add(new BomLine { PartName = "Labor / extra", MaterialCode = "LAB-ASSEMBLY", ManualAmount = 1 });
            calc.Click += (s, e) => Recalc();
            export.Click += (s, e) => Export();
            bottom.Controls.AddRange(new Control[] { addRow, pickName, catalog, calc, export, _total });
            Controls.Add(_grid); Controls.Add(top); Controls.Add(bottom);
        }

        private CostSummary Recalc()
        {
            var sum = _engine.Calculate(_bom, (Currency)_cur.SelectedItem, (double)_waste.Value, (double)_markup.Value, (double)_vat.Value);
            _total.Text = "  Total: " + QuoteFormat.Money(sum.GrandTotal, sum.Currency);
            return sum;
        }

        private void Export()
        {
            var sum = Recalc();
            var q = new QuoteInfo { CompanyName = _company.Text, CustomerName = _customer.Text, ProjectName = _project.Text,
                QuoteNumber = DateTime.Now.ToString("yyyyMMdd-HHmm") };
            string baseName = Path.Combine(_outDir, "Quote_" + q.QuoteNumber);
            ExcelQuoteWriter.Write(baseName + ".xlsx", q, sum);
            PdfQuoteWriter.Write(baseName + ".pdf", q, sum);
            MessageBox.Show("Saved:\n" + baseName + ".xlsx\n" + baseName + ".pdf");
        }
    }
}
