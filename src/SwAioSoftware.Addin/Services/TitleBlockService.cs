using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using SolidWorks.Interop.sldworks;
using SolidWorks.Interop.swconst;

namespace SwAioSoftware.Addin.Services
{
    public sealed class TitleBlockMetadata
    {
        public string PaperSize { get; set; } = "A3";
        public string CompanyName { get; set; } = "NÖ TASARIM";
        public string LogoPath { get; set; } = string.Empty;
        public string PartName { get; set; } = string.Empty;
        public string Material { get; set; } = string.Empty;
        public string DrawnBy { get; set; } = string.Empty;
        public string CheckedBy { get; set; } = string.Empty;
        public string DrawingNumber { get; set; } = string.Empty;
        public string Revision { get; set; } = "00";
        public string Scale { get; set; } = "1:1";
        public string DateText { get; set; } = DateTime.Now.ToString("dd.MM.yyyy");
        public bool SaveAsTemplateFiles { get; set; }
        public string OutputTemplateBaseName { get; set; } = string.Empty;
    }

    public sealed class TitleBlockService
    {
        private readonly ISldWorks _swApp;
        private const double MmToM = 0.001;

        public TitleBlockService(ISldWorks swApp)
        {
            _swApp = swApp;
        }

        public static string GetAssetsAntetDir()
        {
            string dllDir = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location) ?? AppDomain.CurrentDomain.BaseDirectory;
            string installedPath = Path.GetFullPath(Path.Combine(dllDir, "..", "assets", "antetler"));
            if (Directory.Exists(installedPath)) return installedPath;

            string devPath = Path.GetFullPath(Path.Combine(dllDir, "..", "..", "..", "..", "assets", "antetler"));
            return Directory.Exists(devPath) ? devPath : dllDir;
        }

        public static string GetDefaultLogoPath()
        {
            string path = Path.Combine(GetAssetsAntetDir(), "NÖ_Logo.png");
            return File.Exists(path) ? path : string.Empty;
        }

        public TitleBlockMetadata ReadExistingProperties()
        {
            var meta = new TitleBlockMetadata
            {
                LogoPath = GetDefaultLogoPath()
            };

            var doc = _swApp.IActiveDoc2;
            if (doc == null) return meta;

            var propMgr = doc.Extension.CustomPropertyManager[""];
            if (propMgr == null) return meta;

            string company = GetProp(propMgr, "Firma");
            if (!string.IsNullOrEmpty(company)) meta.CompanyName = company;

            meta.PartName = GetProp(propMgr, "ParcaAdi");
            meta.Material = GetProp(propMgr, "Malzeme");
            meta.DrawnBy = GetProp(propMgr, "Cizen");
            meta.CheckedBy = GetProp(propMgr, "Kontrol");
            meta.DrawingNumber = GetProp(propMgr, "ResimNo");

            string rev = GetProp(propMgr, "Revizyon");
            if (!string.IsNullOrEmpty(rev)) meta.Revision = rev;

            string scale = GetProp(propMgr, "Olcek");
            if (!string.IsNullOrEmpty(scale)) meta.Scale = scale;

            return meta;
        }

        public bool GenerateTitleBlockFromScratch(TitleBlockMetadata data, out string resultMessage)
        {
            resultMessage = string.Empty;

            IModelDoc2? doc = _swApp.IActiveDoc2;
            if (doc == null || doc.GetType() != (int)swDocumentTypes_e.swDocDRAWING)
            {
                string defaultDrawTpl = _swApp.GetUserPreferenceStringValue((int)swUserPreferenceStringValue_e.swDefaultTemplateDrawing);
                if (string.IsNullOrEmpty(defaultDrawTpl) || !File.Exists(defaultDrawTpl))
                {
                    string fallback = Path.Combine(GetAssetsAntetDir(), data.PaperSize == "A4" ? "NÖ_A4.DRWDOT" : "NÖ_A3.DRWDOT");
                    defaultDrawTpl = File.Exists(fallback) ? fallback : string.Empty;
                }

                doc = _swApp.NewDocument(defaultDrawTpl, (int)swDwgPaperSizes_e.swDwgPaperA3size, 0.420, 0.297) as IModelDoc2;
                if (doc == null)
                {
                    resultMessage = "Yeni teknik resim belgesi açılamadı.";
                    return false;
                }
            }

            var drawDoc = (IDrawingDoc)doc;
            var sheet = drawDoc.IGetCurrentSheet();
            if (sheet == null)
            {
                resultMessage = "Aktif teknik resim sayfası bulunamadı.";
                return false;
            }

            bool isA4 = data.PaperSize == "A4";
            double sheetW = isA4 ? 0.297 : 0.420;
            double sheetH = isA4 ? 0.210 : 0.297;
            int paperEnum = isA4 ? (int)swDwgPaperSizes_e.swDwgPaperA4size : (int)swDwgPaperSizes_e.swDwgPaperA3size;

            drawDoc.SetupSheet5(
                sheet.GetName(),
                paperEnum,
                (int)swDwgTemplates_e.swDwgTemplateNone,
                1.0,
                1.0,
                true,
                string.Empty,
                sheetW,
                sheetH,
                "Default",
                true);

            // Custom Properties kaydet
            ApplyCustomProperties(doc, data);

            // Sayfa Formatı (Antet) düzenleme moduna gir
            drawDoc.EditTemplate();

            // Mevcut antet çizgilerini/yazılarını temizle
            doc.Extension.SelectAll();
            doc.EditDelete();
            doc.ClearSelection2(true);

            var sketchMgr = doc.SketchManager;
            bool prevAddToDb = sketchMgr.AddToDB;
            bool prevDisplay = sketchMgr.DisplayWhenAdded;
            sketchMgr.AddToDB = true;
            sketchMgr.DisplayWhenAdded = false;

            double m = 10.0 * MmToM; // 10 mm kenar boşluğu
            double xLeft = m;
            double yBottom = m;
            double xRight = sheetW - m;
            double yTop = sheetH - m;

            // 1. Dış Çerçeve
            DrawRect(sketchMgr, xLeft, yBottom, xRight, yTop);

            // 2. Sağ Alt Köşede Antet Bloğu (180 mm x 42 mm)
            double boxW = 180.0 * MmToM;
            double boxH = 42.0 * MmToM;
            double bx0 = xRight - boxW;
            double by0 = yBottom;
            double bx1 = xRight;
            double by1 = yBottom + boxH;

            DrawRect(sketchMgr, bx0, by0, bx1, by1);

            // Sol Logo Hücresi (44 mm genişlik)
            double logoW = 44.0 * MmToM;
            double gx0 = bx0 + logoW;
            DrawLine(sketchMgr, gx0, by0, gx0, by1);

            // Yatay Satır Bölücüleri (alttan yukarı: 10, 20, 30, 42 mm)
            double r1 = by0 + 10.0 * MmToM;
            double r2 = by0 + 20.0 * MmToM;
            double r3 = by0 + 30.0 * MmToM;
            DrawLine(sketchMgr, gx0, r1, bx1, r1);
            DrawLine(sketchMgr, gx0, r2, bx1, r2);
            DrawLine(sketchMgr, gx0, r3, bx1, r3);

            // Dikey Sütun Bölücüleri
            double colMid = gx0 + 68.0 * MmToM;
            double colRight = gx0 + 102.0 * MmToM;
            DrawLine(sketchMgr, colRight, r3, colRight, by1); // Üst satır: Firma | Resim No
            DrawLine(sketchMgr, colRight, r2, colRight, r3);  // 2. satır: Parça Adı | Malzeme
            DrawLine(sketchMgr, colMid, r1, colMid, r2);      // 3. satır: Çizen | Kontrol | Tarih
            DrawLine(sketchMgr, colRight, r1, colRight, r2);
            DrawLine(sketchMgr, colMid, by0, colMid, r1);     // 4. satır: Ölçek | Revizyon | Sayfa
            DrawLine(sketchMgr, colRight, by0, colRight, r1);

            sketchMgr.DisplayWhenAdded = prevDisplay;
            sketchMgr.AddToDB = prevAddToDb;

            // 3. Logo Ekleme (varsa)
            if (!string.IsNullOrWhiteSpace(data.LogoPath) && File.Exists(data.LogoPath))
            {
                var pic = sketchMgr.InsertSketchPicture2(data.LogoPath, false);
                if (pic != null)
                {
                    double pad = 3.0 * MmToM;
                    pic.SetOrigin(bx0 + pad, by0 + pad);
                    pic.SetSize(logoW - 2 * pad, boxH - 2 * pad, true);
                }
            }

            // 4. Antet Etiketleri & Bağlı Özel Özellik ($PRP) Notları
            AddCellField(doc, gx0, r3, colRight - gx0, 12.0 * MmToM, "FİRMA", "$PRP:\"Firma\"", 0.0035);
            AddCellField(doc, colRight, r3, bx1 - colRight, 12.0 * MmToM, "RESİM NO", "$PRP:\"ResimNo\"", 0.0032);

            AddCellField(doc, gx0, r2, colRight - gx0, 10.0 * MmToM, "PARÇA / PROJE ADI", "$PRP:\"ParcaAdi\"", 0.0032);
            AddCellField(doc, colRight, r2, bx1 - colRight, 10.0 * MmToM, "MALZEME", "$PRP:\"Malzeme\"", 0.0028);

            AddCellField(doc, gx0, r1, colMid - gx0, 10.0 * MmToM, "ÇİZEN", "$PRP:\"Cizen\"", 0.0026);
            AddCellField(doc, colMid, r1, colRight - colMid, 10.0 * MmToM, "KONTROL", "$PRP:\"Kontrol\"", 0.0026);
            AddCellField(doc, colRight, r1, bx1 - colRight, 10.0 * MmToM, "TARİH", "$PRP:\"Tarih\"", 0.0026);

            AddCellField(doc, gx0, by0, colMid - gx0, 10.0 * MmToM, "ÖLÇEK", "$PRP:\"Olcek\"", 0.0026);
            AddCellField(doc, colMid, by0, colRight - colMid, 10.0 * MmToM, "REVİZYON", "$PRP:\"Revizyon\"", 0.0026);
            AddCellField(doc, colRight, by0, bx1 - colRight, 10.0 * MmToM, "SAYFA", "$PRP:\"SW-Current Sheet\" / $PRP:\"SW-Total Sheets\"", 0.0026);

            // Sayfa Düzenleme Modundan Çık
            drawDoc.EditSheet();
            doc.ClearSelection2(true);
            doc.ForceRebuild3(false);

            // 5. Şablon olarak dışa aktar (.slddrt + .DRWDOT)
            string savedNote = string.Empty;
            if (data.SaveAsTemplateFiles)
            {
                string outDir = GetAssetsAntetDir();
                Directory.CreateDirectory(outDir);
                string baseName = string.IsNullOrWhiteSpace(data.OutputTemplateBaseName)
                    ? $"Antet_{data.PaperSize}_{DateTime.Now:yyyyMMdd_HHmm}"
                    : data.OutputTemplateBaseName.Trim();

                string slddrtPath = Path.Combine(outDir, $"{baseName}.slddrt");
                string drwdotPath = Path.Combine(outDir, $"{baseName}.DRWDOT");

                sheet.SaveFormat(slddrtPath);
                int errs = 0, warns = 0;
                doc.Extension.SaveAs(drwdotPath, (int)swSaveAsVersion_e.swSaveAsCurrentVersion, (int)swSaveAsOptions_e.swSaveAsOptions_Silent, null, ref errs, ref warns);
                savedNote = $"\n\nŞablon dosyaları kaydedildi:\n- {slddrtPath}\n- {drwdotPath}";
            }

            resultMessage = $"{data.PaperSize} antet sıfırdan oluşturuldu ve aktif teknik resme uygulandı.{savedNote}";
            return true;
        }

        private static void ApplyCustomProperties(IModelDoc2 doc, TitleBlockMetadata data)
        {
            var propMgr = doc.Extension.CustomPropertyManager[""];
            if (propMgr == null) return;

            var props = new Dictionary<string, string>
            {
                ["Firma"] = data.CompanyName,
                ["ParcaAdi"] = data.PartName,
                ["Malzeme"] = data.Material,
                ["Cizen"] = data.DrawnBy,
                ["Kontrol"] = data.CheckedBy,
                ["ResimNo"] = data.DrawingNumber,
                ["Revizyon"] = data.Revision,
                ["Olcek"] = data.Scale,
                ["Tarih"] = data.DateText
            };

            foreach (var kv in props)
            {
                propMgr.Add3(
                    kv.Key,
                    (int)swCustomInfoType_e.swCustomInfoText,
                    kv.Value,
                    (int)swCustomPropertyAddOption_e.swCustomPropertyReplaceValue);
            }
        }

        private static void DrawRect(ISketchManager sm, double x0, double y0, double x1, double y1)
        {
            DrawLine(sm, x0, y0, x1, y0);
            DrawLine(sm, x1, y0, x1, y1);
            DrawLine(sm, x1, y1, x0, y1);
            DrawLine(sm, x0, y1, x0, y0);
        }

        private static void DrawLine(ISketchManager sm, double x0, double y0, double x1, double y1) =>
            sm.CreateLine(x0, y0, 0.0, x1, y1, 0.0);

        private static void AddCellField(IModelDoc2 doc, double x, double y, double w, double h, string label, string valueExpr, double valHeightM)
        {
            // Sol üst küçük başlık
            if (doc.InsertNote(label) is INote lblNote)
            {
                var ann = (IAnnotation)lblNote.GetAnnotation();
                ann?.SetPosition2(x + 1.5 * MmToM, y + h - 1.5 * MmToM, 0.0);
                var tf = lblNote.GetTextFormat() as ITextFormat;
                if (tf != null && ann != null)
                {
                    tf.CharHeight = 0.0018;
                    ann.SetTextFormat(0, false, tf);
                }
            }

            // Hücre içi değer
            if (doc.InsertNote(valueExpr) is INote valNote)
            {
                var ann = (IAnnotation)valNote.GetAnnotation();
                ann?.SetPosition2(x + 2.0 * MmToM, y + h * 0.42, 0.0);
                var tf = valNote.GetTextFormat() as ITextFormat;
                if (tf != null && ann != null)
                {
                    tf.CharHeight = valHeightM;
                    ann.SetTextFormat(0, false, tf);
                }
            }
        }

        private static string GetProp(ICustomPropertyManager propMgr, string name)
        {
            propMgr.Get5(name, false, out _, out string resolvedVal, out _);
            return resolvedVal ?? string.Empty;
        }
    }
}
