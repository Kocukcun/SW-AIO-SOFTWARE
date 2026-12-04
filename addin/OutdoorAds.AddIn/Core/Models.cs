using System.Collections.Generic;

namespace OutdoorAds.AddIn.Core
{
    public enum PriceUnit { SheetM2, LengthM, Piece, Kg, Hour }
    public enum Currency { EUR, USD, TRY }

    public class MaterialItem
    {
        public string Code { get; set; }
        public string Name { get; set; }
        public string Category { get; set; }
        public PriceUnit Unit { get; set; }
        /// <summary>Indicative unit price in EUR (base currency).</summary>
        public double PriceEur { get; set; }
        public double? ThicknessMm { get; set; }
        public string Notes { get; set; }
    }

    public class PartFamily
    {
        public string Family { get; set; }
        public List<string> Names { get; set; } = new List<string>();
    }

    public class CatalogData
    {
        public int Version { get; set; }
        public string Notes { get; set; }
        public Dictionary<string, double> Rates { get; set; } = new Dictionary<string, double>();
        public List<MaterialItem> Materials { get; set; } = new List<MaterialItem>();
        public List<PartFamily> PartNameArchive { get; set; } = new List<PartFamily>();
    }

    /// <summary>One BOM row, extracted from the model or added manually (labor, service).</summary>
    public class BomLine
    {
        public string PartName { get; set; }
        public string MaterialCode { get; set; }
        public int Quantity { get; set; } = 1;
        public double LengthMm { get; set; }
        public double WidthMm { get; set; }
        public double ThicknessMm { get; set; }
        public double VolumeMm3 { get; set; }
        /// <summary>Manual amount (hours, pieces, metres) for rows without geometry.</summary>
        public double ManualAmount { get; set; }
    }

    public class CostLine
    {
        public BomLine Source { get; set; }
        public MaterialItem Material { get; set; }
        public double Amount { get; set; }          // in material's unit, waste included
        public double UnitPrice { get; set; }       // in selected currency
        public double Total { get; set; }           // in selected currency
        public string Warning { get; set; }
    }

    public class CostSummary
    {
        public List<CostLine> Lines { get; set; } = new List<CostLine>();
        public Currency Currency { get; set; }
        public double Subtotal { get; set; }
        public double MarkupPercent { get; set; }
        public double VatPercent { get; set; }
        public double MarkupAmount { get; set; }
        public double VatAmount { get; set; }
        public double GrandTotal { get; set; }
    }

    public class QuoteInfo
    {
        public string CompanyName { get; set; } = "Your Company";
        public string CompanyContact { get; set; } = "";
        public string CustomerName { get; set; } = "";
        public string ProjectName { get; set; } = "";
        public string QuoteNumber { get; set; } = "";
        public string Notes { get; set; } = "";
        /// <summary>Optional logo image path; the logo area stays blank when empty.</summary>
        public string LogoPath { get; set; } = "";
    }
}
