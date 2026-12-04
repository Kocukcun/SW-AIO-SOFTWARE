using System.Collections.Generic;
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
    }

    public sealed class TitleBlockService
    {
        private readonly ISldWorks _swApp;

        public TitleBlockService(ISldWorks swApp)
        {
            _swApp = swApp;
        }

        public bool ApplyCustomProperties(TitleBlockMetadata data)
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

            doc.ForceRebuild3(false);
            return true;
        }
    }
}
