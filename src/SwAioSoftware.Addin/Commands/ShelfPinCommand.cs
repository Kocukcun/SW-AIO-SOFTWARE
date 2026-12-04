using System;
using SolidWorks.Interop.sldworks;
using SolidWorks.Interop.swconst;
using SwAioSoftware.Addin.Services;

namespace SwAioSoftware.Addin.Commands
{
    internal static class ShelfPinCommand
    {
        public static void Execute(ISldWorks swApp)
        {
            try
            {
                new ShelfPinService().Execute(swApp);
            }
            catch (Exception ex)
            {
                swApp.SendMsgToUser2(
                    $"Raf Hareketli Sistem beklenmeyen hata: {ex.Message}",
                    (int)swMessageBoxIcon_e.swMbStop,
                    (int)swMessageBoxBtn_e.swMbOk);
            }
        }
    }
}
