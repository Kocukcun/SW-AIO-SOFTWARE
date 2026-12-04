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
        public string PartName { get; set; } = string.Empty;
        public string Material { get; set; } = string.Empty;
        public string DrawnBy { get; set; } = string.Empty;
        public string CheckedBy { get; set; } = string.Empty;
        public string DrawingNumber { get; set; } = string.Empty;
        public string Revision { get; set; } = "00";
        public string Scale { get; set; } = "1:1";
        public bool ApplySheetFormat { get; set; } = true;
    }

    public sealed class TitleBlockService
    {
        private readonly ISldWorks _swApp;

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

        public TitleBlockMetadata ReadExistingProperties()
        {
            var meta = new TitleBlockMetadata();
            var doc = _swApp.IActiveDoc2;
            if (doc == null) return meta;

            var propMgr = doc.Extension.CustomPropertyManager[""];
            if (propMgr == null) return meta;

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

        public bool CreateNewDrawingFromTemplate(string paperSize)
        {
            string templateFile = Path.Combine(GetAssetsAntetDir(), paperSize == "A4" ? "NÖ_A4.DRWDOT" : "NÖ_A3.DRWDOT");
            if (!File.Exists(templateFile)) return false;

            var newDoc = _swApp.NewDocument(templateFile, 0, 0, 0) as IModelDoc2;
            return newDoc != null;
        }

        public bool ApplyToActiveDocument(TitleBlockMetadata data)
        {
            var doc = _swApp.IActiveDoc2;
            if (doc == null) return false;

            var propMgr = doc.Extension.CustomPropertyManager[""];
            if (propMgr == null) return false;

            var props = new Dictionary<string, string>
            {
                ["ParcaAdi"] = data.PartName,
                ["Malzeme"] = data.Material,
                ["Cizen"] = data.DrawnBy,
                ["Kontrol"] = data.CheckedBy,
                ["ResimNo"] = data.DrawingNumber,
                ["Revizyon"] = data.Revision,
                ["Olcek"] = data.Scale
            };

            foreach (var kv in props)
            {
                propMgr.Add3(
                    kv.Key,
                    (int)swCustomInfoType_e.swCustomInfoText,
                    kv.Value,
                    (int)swCustomPropertyAddOption_e.swCustomPropertyReplaceValue);
            }

            if (data.ApplySheetFormat && doc.GetType() == (int)swDocumentTypes_e.swDocDRAWING)
            {
                var drawDoc = (IDrawingDoc)doc;
                var sheet = drawDoc.IGetCurrentSheet();
                string formatPath = Path.Combine(GetAssetsAntetDir(), data.PaperSize == "A4" ? "NÖ_A4.slddrt" : "NÖ_A3.slddrt");

                if (sheet != null && File.Exists(formatPath))
                {
                    int paperEnum = data.PaperSize == "A4"
                        ? (int)swDwgPaperSizes_e.swDwgPaperA4size
                        : (int)swDwgPaperSizes_e.swDwgPaperA3size;
                    double w = data.PaperSize == "A4" ? 0.297 : 0.420;
                    double h = data.PaperSize == "A4" ? 0.210 : 0.297;

                    drawDoc.SetupSheet5(
                        sheet.GetName(),
                        paperEnum,
                        (int)swDwgTemplates_e.swDwgTemplateCustom,
                        1.0,
                        1.0,
                        true,
                        formatPath,
                        w,
                        h,
                        "Default",
                        true);
                }
            }

            doc.ForceRebuild3(false);
            return true;
        }

        private static string GetProp(ICustomPropertyManager propMgr, string name)
        {
            propMgr.Get5(name, false, out _, out string resolvedVal, out _);
            return resolvedVal ?? string.Empty;
        }
    }
}
