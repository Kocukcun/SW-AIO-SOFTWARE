using System;
using System.IO;
using ClosedXML.Excel;
using OutdoorAds.AddIn.Core;

namespace OutdoorAds.AddIn.Quote
{
    public static class ExcelQuoteWriter
    {
        public static void Write(string path, QuoteInfo q, CostSummary s)
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet("Quote");
                // A1:B4 is a blank area reserved for the company logo.
                if (!string.IsNullOrEmpty(q.LogoPath) && File.Exists(q.LogoPath))
                    ws.AddPicture(q.LogoPath).MoveTo(ws.Cell("A1")).Scale(0.3);
                ws.Cell("D1").Value = q.CompanyName; ws.Cell("D1").Style.Font.Bold = true; ws.Cell("D1").Style.Font.FontSize = 16;
                ws.Cell("D2").Value = q.CompanyContact;
                ws.Cell("A6").Value = "Quote No:"; ws.Cell("B6").Value = q.QuoteNumber;
                ws.Cell("A7").Value = "Date:"; ws.Cell("B7").Value = DateTime.Now.ToString("yyyy-MM-dd");
                ws.Cell("A8").Value = "Customer:"; ws.Cell("B8").Value = q.CustomerName;
                ws.Cell("A9").Value = "Project:"; ws.Cell("B9").Value = q.ProjectName;
                int r = 11;
                string[] h = { "#", "Part", "Material", "Qty", "Amount", "Unit", "Unit price", "Total" };
                for (int i = 0; i < h.Length; i++)
                {
                    var c = ws.Cell(r, i + 1); c.Value = h[i]; c.Style.Font.Bold = true;
                    c.Style.Fill.BackgroundColor = XLColor.LightGray;
                }
                int n = 0;
                foreach (var l in s.Lines)
                {
                    r++; n++;
                    ws.Cell(r, 1).Value = n;
                    ws.Cell(r, 2).Value = l.Source.PartName;
                    ws.Cell(r, 3).Value = l.Material != null ? l.Material.Name : (l.Source.MaterialCode + " (?)");
                    ws.Cell(r, 4).Value = l.Source.Quantity;
                    ws.Cell(r, 5).Value = Math.Round(l.Amount, 3);
                    ws.Cell(r, 6).Value = l.Material != null ? QuoteFormat.Unit(l.Material.Unit) : "";
                    ws.Cell(r, 7).Value = Math.Round(l.UnitPrice, 2);
                    ws.Cell(r, 8).Value = Math.Round(l.Total, 2);
                }
                string cur = QuoteFormat.Symbol(s.Currency);
                r += 2;
                ws.Cell(r, 7).Value = "Subtotal (" + cur + ")"; ws.Cell(r, 8).Value = Math.Round(s.Subtotal, 2); r++;
                ws.Cell(r, 7).Value = "Markup " + s.MarkupPercent + "%"; ws.Cell(r, 8).Value = Math.Round(s.MarkupAmount, 2); r++;
                ws.Cell(r, 7).Value = "VAT " + s.VatPercent + "%"; ws.Cell(r, 8).Value = Math.Round(s.VatAmount, 2); r++;
                ws.Cell(r, 7).Value = "TOTAL (" + cur + ")"; ws.Cell(r, 8).Value = Math.Round(s.GrandTotal, 2);
                ws.Range(r, 7, r, 8).Style.Font.Bold = true;
                if (!string.IsNullOrEmpty(q.Notes)) ws.Cell(r + 2, 1).Value = q.Notes;
                ws.Columns().AdjustToContents();
                wb.SaveAs(path);
            }
        }
    }
}
