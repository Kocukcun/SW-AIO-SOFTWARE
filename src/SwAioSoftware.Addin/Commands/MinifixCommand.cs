using SolidWorks.Interop.sldworks;
using SolidWorks.Interop.swconst;

namespace SwAioSoftware.Addin.Commands
{
    internal static class MinifixCommand
    {
        public static void Execute(ISldWorks swApp)
        {
            var doc = swApp.IActiveDoc2;
            if (doc == null || doc.GetType() != (int)swDocumentTypes_e.swDocPART)
            {
                swApp.SendMsgToUser2(
                    "Minifix Sistem için lütfen bir Parça (.SLDPRT) belgesi açın.\nKullanım: Önce kamlı yüzey, sonra dübelli yüzey seçin.",
                    (int)swMessageBoxIcon_e.swMbWarning,
                    (int)swMessageBoxBtn_e.swMbOk);
                return;
            }

            // TODO: Port MinifixDowelMacro.bas into C# with selection validation
            swApp.SendMsgToUser2(
                "Minifix Sistem modülü hazır — önce kamlı yüzey, sonra dübelli yüzey seçimiyle çalışacak.",
                (int)swMessageBoxIcon_e.swMbInformation,
                (int)swMessageBoxBtn_e.swMbOk);
        }
    }
}
