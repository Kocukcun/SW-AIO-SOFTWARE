using System;
using System.Collections.Generic;
using System.Linq;
using OutdoorAds.AddIn.Core;

namespace OutdoorAds.AddIn.Costing
{
    public class CostEngine
    {
        private readonly CatalogData _cat;
        public CostEngine(CatalogData catalog) { _cat = catalog; }

        public double Rate(Currency c) => _cat.Rates.TryGetValue(c.ToString(), out var r) ? r : 1.0;

        /// <param name="wastePercent">Material waste (applied to sheet/length/kg only).</param>
        public CostSummary Calculate(IEnumerable<BomLine> bom, Currency cur,
            double wastePercent, double markupPercent, double vatPercent)
        {
            var s = new CostSummary { Currency = cur, MarkupPercent = markupPercent, VatPercent = vatPercent };
            double rate = Rate(cur);
            foreach (var b in bom)
            {
                var cl = new CostLine { Source = b };
                cl.Material = _cat.Materials.FirstOrDefault(m =>
                    string.Equals(m.Code, b.MaterialCode, StringComparison.OrdinalIgnoreCase));
                if (cl.Material == null) { cl.Warning = "Material not in catalog"; s.Lines.Add(cl); continue; }

                double waste = 1 + wastePercent / 100.0;
                double amount;
                switch (cl.Material.Unit)
                {
                    case PriceUnit.SheetM2:
                        // Use L x W when available, otherwise volume / thickness.
                        double areaMm2 = b.LengthMm > 0 && b.WidthMm > 0 ? b.LengthMm * b.WidthMm
                            : (b.ThicknessMm > 0 ? b.VolumeMm3 / b.ThicknessMm : 0);
                        amount = b.ManualAmount > 0 ? b.ManualAmount : areaMm2 / 1e6 * b.Quantity * waste; break;
                    case PriceUnit.LengthM:
                        amount = b.ManualAmount > 0 ? b.ManualAmount : b.LengthMm / 1000.0 * b.Quantity * waste; break;
                    case PriceUnit.Kg:
                        amount = b.ManualAmount > 0 ? b.ManualAmount : b.VolumeMm3 / 1e9 * 7850 * b.Quantity * waste; break;
                    default: // Piece, Hour
                        amount = b.ManualAmount > 0 ? b.ManualAmount : b.Quantity; break;
                }
                cl.Amount = amount;
                cl.UnitPrice = cl.Material.PriceEur * rate;
                cl.Total = amount * cl.UnitPrice;
                s.Lines.Add(cl);
            }
            s.Subtotal = s.Lines.Sum(l => l.Total);
            s.MarkupAmount = s.Subtotal * markupPercent / 100.0;
            s.VatAmount = (s.Subtotal + s.MarkupAmount) * vatPercent / 100.0;
            s.GrandTotal = s.Subtotal + s.MarkupAmount + s.VatAmount;
            return s;
        }
    }
}
