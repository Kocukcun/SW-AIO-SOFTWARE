using System;
using SolidWorks.Interop.sldworks;
using SolidWorks.Interop.swconst;
using SwAioSoftware.Addin.Services;

namespace SwAioSoftware.Addin.Commands
{
    internal static class MinifixCommand
    {
        public static void Execute(ISldWorks swApp)
        {
            try
            {
                new MinifixService().Execute(swApp);
            }
            catch (Exception ex)
            {
                swApp.SendMsgToUser2(
                    $"Minifix Sistem beklenmeyen hata: {ex.Message}",
                    (int)swMessageBoxIcon_e.swMbStop,
                    (int)swMessageBoxBtn_e.swMbOk);
            }
        }
    }
}
