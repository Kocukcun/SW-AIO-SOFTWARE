using SolidWorks.Interop.sldworks;
using SolidWorks.Interop.swconst;

namespace SwAioSoftware.Addin.Commands
{
    internal static class ExplodeCommand
    {
        public static void Execute(ISldWorks swApp)
        {
            var doc = swApp.IActiveDoc2;
            if (doc == null)
            {
                swApp.SendMsgToUser2(
                    "Patlatma Sistem için lütfen açık bir belge bulundurun (seçim yapmadan çalıştırın).",
                    (int)swMessageBoxIcon_e.swMbWarning,
                    (int)swMessageBoxBtn_e.swMbOk);
                return;
            }

            // TODO: Implement Patlatma_Sistem logic
            swApp.SendMsgToUser2(
                "Patlatma Sistem modülü hazır.",
                (int)swMessageBoxIcon_e.swMbInformation,
                (int)swMessageBoxBtn_e.swMbOk);
        }
    }
}
