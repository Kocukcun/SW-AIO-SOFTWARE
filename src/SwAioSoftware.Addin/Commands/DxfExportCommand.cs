using SolidWorks.Interop.sldworks;
using SolidWorks.Interop.swconst;

namespace SwAioSoftware.Addin.Commands
{
    internal static class DxfExportCommand
    {
        public static void Execute(ISldWorks swApp)
        {
            var doc = swApp.IActiveDoc2;
            if (doc == null || doc.GetType() != (int)swDocumentTypes_e.swDocPART)
            {
                swApp.SendMsgToUser2(
                    "DXF Sistemi için lütfen bir Parça (.SLDPRT) belgesi açın.",
                    (int)swMessageBoxIcon_e.swMbWarning,
                    (int)swMessageBoxBtn_e.swMbOk);
                return;
            }

            // TODO: Port DXF_Sistemi1.bas (1:1 layered panel DXF exporter) into C#
            swApp.SendMsgToUser2(
                "DXF Sistemi modülü hazır — VBA mantığı C# servisine aktarılıyor.",
                (int)swMessageBoxIcon_e.swMbInformation,
                (int)swMessageBoxBtn_e.swMbOk);
        }
    }
}
