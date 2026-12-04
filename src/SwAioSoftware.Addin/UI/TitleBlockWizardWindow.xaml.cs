using System.Windows;
using System.Windows.Controls;
using Microsoft.Win32;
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
            CompanyNameBox.Text = existing.CompanyName;
            LogoPathBox.Text = existing.LogoPath;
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

        private void OnBrowseLogoClick(object sender, RoutedEventArgs e)
        {
            var dlg = new OpenFileDialog
            {
                Filter = "Görsel Dosyaları (*.png;*.jpg;*.jpeg)|*.png;*.jpg;*.jpeg"
            };
            if (dlg.ShowDialog() == true)
            {
                LogoPathBox.Text = dlg.FileName;
            }
        }

        private void OnGenerateClick(object sender, RoutedEventArgs e)
        {
            var meta = new TitleBlockMetadata
            {
                PaperSize = SelectedPaperSize,
                CompanyName = CompanyNameBox.Text,
                LogoPath = LogoPathBox.Text,
                PartName = PartNameBox.Text,
                Material = MaterialBox.Text,
                DrawnBy = DrawnByBox.Text,
                CheckedBy = CheckedByBox.Text,
                DrawingNumber = DrawingNumberBox.Text,
                Revision = RevisionBox.Text,
                Scale = ScaleBox.Text,
                SaveAsTemplateFiles = SaveTemplatesCheck.IsChecked == true,
                OutputTemplateBaseName = TemplateNameBox.Text
            };

            if (_service.GenerateTitleBlockFromScratch(meta, out string msg))
            {
                _swApp.SendMsgToUser2(msg, (int)swMessageBoxIcon_e.swMbInformation, (int)swMessageBoxBtn_e.swMbOk);
                Close();
            }
            else
            {
                _swApp.SendMsgToUser2(msg, (int)swMessageBoxIcon_e.swMbWarning, (int)swMessageBoxBtn_e.swMbOk);
            }
        }
    }
}
