using SolidWorks.Interop.sldworks;
using SolidWorks.Interop.swconst;

namespace SwAioSoftware.Addin.Commands
{
    internal static class ExplodeCommand
    {
        public static void Execute(ISldWorks swApp)
        {
            var doc = swApp.IActiveDoc2;
            if (doc == null || doc.GetType() != (int)swDocumentTypes_e.swDocPART)
            {
                swApp.SendMsgToUser2(
                    "Patlatma Sistem için lütfen açık bir Çok Gövdeli Parça (.SLDPRT) belgesi bulundurun (seçim yapmadan çalıştırın).",
                    (int)swMessageBoxIcon_e.swMbWarning,
                    (int)swMessageBoxBtn_e.swMbOk);
                return;
            }

            // TODO: Implement Multibody Part Patlatma_Sistem logic
            swApp.SendMsgToUser2(
                "Patlatma Sistem modülü hazır (Çok Gövdeli Parça).",
                (int)swMessageBoxIcon_e.swMbInformation,
                (int)swMessageBoxBtn_e.swMbOk);
        }
    }
}
