using System.Windows;
using System.Windows.Controls;
using SolidWorks.Interop.sldworks;
using SwAioSoftware.Addin.Commands;
using SwAioSoftware.Addin.Services;

namespace SwAioSoftware.Addin.UI
{
    public partial class TaskPaneControl : UserControl
    {
        private readonly ISldWorks _swApp;
        private readonly UpdateService _updateService = new();

        public TaskPaneControl(ISldWorks swApp)
        {
            InitializeComponent();
            _swApp = swApp;
            RenderView.Initialize(swApp);
            ApiKeyBox.Password = AiRenderService.LoadApiKey();
        }

        private void OnDxfClick(object sender, RoutedEventArgs e) => DxfExportCommand.Execute(_swApp);
        private void OnMinifixClick(object sender, RoutedEventArgs e) => MinifixCommand.Execute(_swApp);
        private void OnShelfPinClick(object sender, RoutedEventArgs e) => ShelfPinCommand.Execute(_swApp);
        private void OnExplodeClick(object sender, RoutedEventArgs e) => ExplodeCommand.Execute(_swApp);
        private void OnBomClick(object sender, RoutedEventArgs e) => BomBalloonCommand.Execute(_swApp);
        private void OnTitleBlockWizardClick(object sender, RoutedEventArgs e) => TitleBlockWizardCommand.Execute(_swApp);

        private void OnSaveApiKeyClick(object sender, RoutedEventArgs e)
        {
            AiRenderService.SaveApiKey(ApiKeyBox.Password);
            UpdateStatusText.Text = "API anahtarı yerel olarak kaydedildi.";
        }

        private async void OnCheckUpdatesClick(object sender, RoutedEventArgs e)
        {
            UpdateStatusText.Text = "Kontrol ediliyor...";
            var res = await _updateService.CheckForUpdatesAsync();
            UpdateStatusText.Text = res.UpdateAvailable
                ? $"Yeni sürüm mevcut: v{res.LatestVersion}"
                : "Eklenti güncel (v1.1.0).";
        }
    }
}
