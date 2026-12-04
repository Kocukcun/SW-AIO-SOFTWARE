using SolidWorks.Interop.sldworks;
using SolidWorks.Interop.swconst;

namespace SwAioSoftware.Addin.Commands
{
    internal static class ShelfPinCommand
    {
        public static void Execute(ISldWorks swApp)
        {
            var doc = swApp.IActiveDoc2;
            if (doc == null || doc.GetType() != (int)swDocumentTypes_e.swDocPART)
            {
                swApp.SendMsgToUser2(
                    "Raf Hareketli Sistem için lütfen bir Parça (.SLDPRT) belgesi açın.\nKullanım: Önce dikme yüzeyi, sonra raf alt yüzeyi seçin.",
                    (int)swMessageBoxIcon_e.swMbWarning,
                    (int)swMessageBoxBtn_e.swMbOk);
                return;
            }

            // TODO: Port ShelfPinMacro.bas into C#
            swApp.SendMsgToUser2(
                "Raf Hareketli Sistem modülü hazır — önce dikme yüzeyi, sonra raf alt yüzeyi seçimiyle çalışacak.",
                (int)swMessageBoxIcon_e.swMbInformation,
                (int)swMessageBoxBtn_e.swMbOk);
        }
    }
}
