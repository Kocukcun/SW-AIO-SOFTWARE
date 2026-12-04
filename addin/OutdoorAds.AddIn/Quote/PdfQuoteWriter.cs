using System;
using System.Globalization;
using System.IO;
using PdfSharp;
using PdfSharp.Drawing;
using PdfSharp.Pdf;
using OutdoorAds.AddIn.Core;

namespace OutdoorAds.AddIn.Quote
{
    public static class PdfQuoteWriter
    {
        private static string N(double v) => v.ToString("N2", CultureInfo.InvariantCulture);

        public static void Write(string path, QuoteInfo q, CostSummary s)
        {
            var doc = new PdfDocument();
            var page = doc.AddPage(); page.Size = PageSize.A4;
            var gfx = XGraphics.FromPdfPage(page);
            var f = new XFont("Arial", 9, XFontStyle.Regular);
            var fb = new XFont("Arial", 9, XFontStyle.Bold);
            var title = new XFont("Arial", 16, XFontStyle.Bold);
            double y = 40;

            // Reserved logo area on the left (left blank when no logo is configured).
            if (!string.IsNullOrEmpty(q.LogoPath) && File.Exists(q.LogoPath))
                gfx.DrawImage(XImage.FromFile(q.LogoPath), 40, y, 120, 60);
            gfx.DrawString(q.CompanyName ?? "", title, XBrushes.Black, 180, y + 16);
            gfx.DrawString(q.CompanyContact ?? "", f, XBrushes.Black, 180, y + 34);
            y += 90;
            gfx.DrawString("QUOTATION", title, XBrushes.Black, 40, y); y += 22;
            string[,] info = {
                { "Quote No:", q.QuoteNumber }, { "Date:", DateTime.Now.ToString("yyyy-MM-dd") },
                { "Customer:", q.CustomerName }, { "Project:", q.ProjectName } };
            for (int i = 0; i < 4; i++)
            {
                gfx.DrawString(info[i, 0], fb, XBrushes.Black, 40, y);
                gfx.DrawString(info[i, 1] ?? "", f, XBrushes.Black, 110, y); y += 14;
            }
            y += 10;
            double[] x = { 40, 60, 200, 330, 370, 440, 500 };
            string[] h = { "#", "Part", "Material", "Qty", "Amount", "Unit price", "Total" };
            for (int i = 0; i < h.Length; i++) gfx.DrawString(h[i], fb, XBrushes.Black, x[i], y);
            y += 4; gfx.DrawLine(XPens.Black, 40, y, 555, y); y += 12;
            int n = 0;
            foreach (var l in s.Lines)
            {
                if (y > 760)
                {
                    page = doc.AddPage(); page.Size = PageSize.A4;
                    gfx = XGraphics.FromPdfPage(page); y = 40;
                }
                n++;
                string mat = l.Material != null ? l.Material.Name : l.Source.MaterialCode + " (?)";
                if (mat.Length > 24) mat = mat.Substring(0, 24) + "..";
                string pn = l.Source.PartName ?? ""; if (pn.Length > 24) pn = pn.Substring(0, 24) + "..";
                string unit = l.Material != null ? QuoteFormat.Unit(l.Material.Unit) : "";
                gfx.DrawString(n.ToString(), f, XBrushes.Black, x[0], y);
                gfx.DrawString(pn, f, XBrushes.Black, x[1], y);
                gfx.DrawString(mat, f, XBrushes.Black, x[2], y);
                gfx.DrawString(l.Source.Quantity.ToString(), f, XBrushes.Black, x[3], y);
                gfx.DrawString(l.Amount.ToString("0.###", CultureInfo.InvariantCulture) + " " + unit, f, XBrushes.Black, x[4], y);
                gfx.DrawString(N(l.UnitPrice), f, XBrushes.Black, x[5], y);
                gfx.DrawString(N(l.Total), f, XBrushes.Black, x[6], y);
                y += 13;
            }
            y += 6; gfx.DrawLine(XPens.Black, 330, y, 555, y); y += 14;
            gfx.DrawString("Subtotal", f, XBrushes.Black, 330, y); gfx.DrawString(QuoteFormat.Money(s.Subtotal, s.Currency), f, XBrushes.Black, 455, y); y += 14;
            gfx.DrawString("Markup " + s.MarkupPercent + "%", f, XBrushes.Black, 330, y); gfx.DrawString(QuoteFormat.Money(s.MarkupAmount, s.Currency), f, XBrushes.Black, 455, y); y += 14;
            gfx.DrawString("VAT " + s.VatPercent + "%", f, XBrushes.Black, 330, y); gfx.DrawString(QuoteFormat.Money(s.VatAmount, s.Currency), f, XBrushes.Black, 455, y); y += 14;
            gfx.DrawString("TOTAL", fb, XBrushes.Black, 330, y); gfx.DrawString(QuoteFormat.Money(s.GrandTotal, s.Currency), fb, XBrushes.Black, 455, y); y += 14;
            if (!string.IsNullOrEmpty(q.Notes)) { y += 10; gfx.DrawString(q.Notes, f, XBrushes.Black, 40, y); }
            doc.Save(path);
        }
    }
}
