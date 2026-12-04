using SolidWorks.Interop.sldworks;
using SolidWorks.Interop.swconst;

namespace SwAioSoftware.Addin.Commands
{
    internal static class BomBalloonCommand
    {
        public static void Execute(ISldWorks swApp)
        {
            var doc = swApp.IActiveDoc2;
            if (doc == null || doc.GetType() != (int)swDocumentTypes_e.swDocDRAWING)
            {
                swApp.SendMsgToUser2(
                    "BOM ve Balon Sistem için lütfen bir Teknik Resim (.SLDDRW) belgesinde patlama görünümünü seçin.",
                    (int)swMessageBoxIcon_e.swMbWarning,
                    (int)swMessageBoxBtn_e.swMbOk);
                return;
            }

            // TODO: Implement BOM_VE_BALON_Sistem logic
            swApp.SendMsgToUser2(
                "BOM ve Balon Sistem modülü hazır.",
                (int)swMessageBoxIcon_e.swMbInformation,
                (int)swMessageBoxBtn_e.swMbOk);
        }
    }
}
