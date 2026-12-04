using System;
using SolidWorks.Interop.sldworks;
using SolidWorks.Interop.swconst;
using SwAioSoftware.Addin.Services;

namespace SwAioSoftware.Addin.Commands
{
    internal static class DxfExportCommand
    {
        public static void Execute(ISldWorks swApp)
        {
            try
            {
                var service = new DxfExportService();
                var result = service.ExportActivePart(swApp);

                swApp.SendMsgToUser2(
                    result.Message,
                    result.Success ? (int)swMessageBoxIcon_e.swMbInformation : (int)swMessageBoxIcon_e.swMbWarning,
                    (int)swMessageBoxBtn_e.swMbOk);
            }
            catch (Exception ex)
            {
                swApp.SendMsgToUser2(
                    $"DXF Sistemi beklenmeyen hata: {ex.Message}",
                    (int)swMessageBoxIcon_e.swMbStop,
                    (int)swMessageBoxBtn_e.swMbOk);
            }
        }
    }
}
