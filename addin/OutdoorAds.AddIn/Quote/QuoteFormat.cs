using System.Globalization;
using OutdoorAds.AddIn.Core;

namespace OutdoorAds.AddIn.Quote
{
    internal static class QuoteFormat
    {
        public static string Symbol(Currency c) => c == Currency.EUR ? "€" : c == Currency.USD ? "$" : "₺";
        public static string Money(double v, Currency c) =>
            v.ToString("N2", CultureInfo.InvariantCulture) + " " + Symbol(c);
        public static string Unit(PriceUnit u)
        {
            switch (u)
            {
                case PriceUnit.SheetM2: return "m²";
                case PriceUnit.LengthM: return "m";
                case PriceUnit.Kg: return "kg";
                case PriceUnit.Hour: return "h";
                default: return "pcs";
            }
        }
    }
}
