using System;
using System.IO;
using SolidWorks.Interop.sldworks;

namespace SwAioSoftware.Addin.Services
{
    public sealed class ViewportCaptureService
    {
        private readonly ISldWorks _swApp;

        public ViewportCaptureService(ISldWorks swApp)
        {
            _swApp = swApp;
        }

        public string? CaptureActiveViewport()
        {
            var doc = _swApp.IActiveDoc2;
            if (doc == null) return null;

            var view = doc.ActiveView as IModelView;
            if (view == null) return null;

            string tempDir = Path.Combine(Path.GetTempPath(), "SwAioSoftware", "Captures");
            Directory.CreateDirectory(tempDir);

            string filePath = Path.Combine(tempDir, $"viewport_{DateTime.Now:yyyyMMdd_HHmmss}.bmp");
            bool ok = doc.SaveBMP(filePath, 0, 0);
            return ok && File.Exists(filePath) ? filePath : null;
        }
    }
}
