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

            var existing = _service.ReadExistingProperties();
            PartNameBox.Text = existing.PartName;
            MaterialBox.Text = existing.Material;
            DrawnByBox.Text = existing.DrawnBy;
            CheckedByBox.Text = existing.CheckedBy;
            DrawingNumberBox.Text = existing.DrawingNumber;
            RevisionBox.Text = existing.Revision;
            ScaleBox.Text = existing.Scale;
        }

        private string SelectedPaperSize =>
            ((PaperSizeBox.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? "A3").StartsWith("A3") ? "A3" : "A4";

        private void OnCancelClick(object sender, RoutedEventArgs e) => Close();

        private void OnNewDrawingClick(object sender, RoutedEventArgs e)
        {
            if (!_service.CreateNewDrawingFromTemplate(SelectedPaperSize))
            {
                _swApp.SendMsgToUser2(
                    $"{SelectedPaperSize} şablon dosyası (NÖ_{SelectedPaperSize}.DRWDOT) bulunamadı.",
                    (int)swMessageBoxIcon_e.swMbWarning,
                    (int)swMessageBoxBtn_e.swMbOk);
            }
        }

        private void OnApplyClick(object sender, RoutedEventArgs e)
        {
            var meta = new TitleBlockMetadata
            {
                PaperSize = SelectedPaperSize,
                PartName = PartNameBox.Text,
                Material = MaterialBox.Text,
                DrawnBy = DrawnByBox.Text,
                CheckedBy = CheckedByBox.Text,
                DrawingNumber = DrawingNumberBox.Text,
                Revision = RevisionBox.Text,
                Scale = ScaleBox.Text,
                ApplySheetFormat = ApplySheetFormatCheck.IsChecked == true
            };

            if (_service.ApplyToActiveDocument(meta))
            {
                _swApp.SendMsgToUser2(
                    "Antet ve özel özellikler aktif belgeye uygulandı.",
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
