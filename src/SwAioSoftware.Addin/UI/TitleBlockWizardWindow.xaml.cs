using System.Windows;
using System.Windows.Controls;
using SolidWorks.Interop.sldworks;
using SolidWorks.Interop.swconst;
using SwAioSoftware.Addin.Services;

namespace SwAioSoftware.Addin.UI
{
    public partial class TitleBlockWizardWindow : Window
    {
        private readonly ISldWorks _swApp;
        private readonly TitleBlockService _service;

        public TitleBlockWizardWindow(ISldWorks swApp)
        {
            InitializeComponent();
            _swApp = swApp;
            _service = new TitleBlockService(swApp);
        }

        private void OnCancelClick(object sender, RoutedEventArgs e) => Close();

        private void OnApplyClick(object sender, RoutedEventArgs e)
        {
            string paper = ((PaperSizeBox.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? "A3").StartsWith("A3")
                ? "A3"
                : "A4";

            var meta = new TitleBlockMetadata
            {
                PaperSize = paper,
                PartName = PartNameBox.Text,
                Material = MaterialBox.Text,
                DrawnBy = DrawnByBox.Text,
                CheckedBy = CheckedByBox.Text,
                DrawingNumber = DrawingNumberBox.Text,
                Revision = RevisionBox.Text,
                Scale = ScaleBox.Text
            };

            if (_service.ApplyCustomProperties(meta))
            {
                _swApp.SendMsgToUser2(
                    "Antet özel özellikleri aktif belgeye uygulandı.",
                    (int)swMessageBoxIcon_e.swMbInformation,
                    (int)swMessageBoxBtn_e.swMbOk);
                Close();
            }
            else
            {
                _swApp.SendMsgToUser2(
                    "Aktif bir SolidWorks belgesi bulunamadı.",
                    (int)swMessageBoxIcon_e.swMbWarning,
                    (int)swMessageBoxBtn_e.swMbOk);
            }
        }
    }
}
