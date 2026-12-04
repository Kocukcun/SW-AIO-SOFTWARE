using SolidWorks.Interop.sldworks;
using SwAioSoftware.Addin.UI;

namespace SwAioSoftware.Addin.Commands
{
    internal static class TitleBlockWizardCommand
    {
        public static void Execute(ISldWorks swApp)
        {
            var window = new TitleBlockWizardWindow(swApp);
            window.ShowDialog();
        }
    }
}
