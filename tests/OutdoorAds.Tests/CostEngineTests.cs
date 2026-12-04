using System.Collections.Generic;
using System.Linq;
using OutdoorAds.AddIn.Core;
using OutdoorAds.AddIn.Costing;
using Xunit;

namespace OutdoorAds.Tests
{
    public class CostEngineTests
    {
        [Fact]
        public void Catalog_LoadsEmbeddedItems_WithUniqueCodes()
        {
            var cat = CatalogStore.Load();
            Assert.NotNull(cat);
            Assert.True(cat.Materials.Count > 100);
            var distinctCodes = cat.Materials.Select(m => m.Code.ToUpperInvariant()).Distinct().Count();
            Assert.Equal(cat.Materials.Count, distinctCodes);
        }

        [Fact]
        public void CostEngine_CalculatesSheetM2_WithWasteAndCurrency()
        {
            var cat = new CatalogData
            {
                Rates = new Dictionary<string, double> { { "EUR", 1.0 }, { "TRY", 35.0 } },
                Materials = new List<MaterialItem>
                {
                    new MaterialItem { Code = "ACP-4", Name = "ACP 4mm", Unit = PriceUnit.SheetM2, PriceEur = 10.0 }
                }
            };
            var bom = new List<BomLine>
            {
                new BomLine { PartName = "Front Panel", MaterialCode = "ACP-4", Quantity = 2, LengthMm = 1000, WidthMm = 500, ThicknessMm = 4 }
            };

            var summary = new CostEngine(cat).Calculate(bom, Currency.TRY, wastePercent: 10, markupPercent: 0, vatPercent: 20);

            // Area = 0.5 m2 * 2 pcs * 1.10 waste = 1.1 m2; Unit price = 350 TRY; Subtotal = 385 TRY; GrandTotal = 462 TRY
            Assert.Single(summary.Lines);
            Assert.Equal(1.1, summary.Lines[0].Amount, 4);
            Assert.Equal(385.0, summary.Subtotal, 2);
            Assert.Equal(462.0, summary.GrandTotal, 2);
        }

        [Fact]
        public void CostEngine_FlagsUnknownMaterialCode()
        {
            var cat = new CatalogData
            {
                Rates = new Dictionary<string, double> { { "EUR", 1.0 } },
                Materials = new List<MaterialItem>()
            };
            var bom = new List<BomLine> { new BomLine { PartName = "Unknown", MaterialCode = "NO-SUCH-CODE", Quantity = 1 } };

            var summary = new CostEngine(cat).Calculate(bom, Currency.EUR, 0, 0, 0);

            Assert.Single(summary.Lines);
            Assert.Null(summary.Lines[0].Material);
            Assert.False(string.IsNullOrEmpty(summary.Lines[0].Warning));
            Assert.Equal(0.0, summary.GrandTotal, 2);
        }
    }
}
