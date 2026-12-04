using System;
using SolidWorks.Interop.sldworks;
using SolidWorks.Interop.swconst;
using SwAioSoftware.Addin.Services;

namespace SwAioSoftware.Addin.Commands
{
    internal static class BomBalloonCommand
    {
        public static void Execute(ISldWorks swApp)
        {
            try
            {
                new BomBalloonService().Execute(swApp);
            }
            catch (Exception ex)
            {
                swApp.SendMsgToUser2(
                    $"BOM ve Balon Sistem beklenmeyen hata: {ex.Message}",
                    (int)swMessageBoxIcon_e.swMbStop,
                    (int)swMessageBoxBtn_e.swMbOk);
            }
        }
    }
}
