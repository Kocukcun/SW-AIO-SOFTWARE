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
        private UpdateCheckResult? _pendingUpdate;

        public TaskPaneControl(ISldWorks swApp)
        {
            InitializeComponent();
            _swApp = swApp;
            RenderView.Initialize(swApp);
            ApiKeyBox.Password = AiRenderService.LoadApiKey();
            GitHubTokenBox.Password = UpdateService.LoadGitHubToken();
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
            UpdateStatusText.Text = "Gemini API anahtarı yerel olarak kaydedildi.";
        }

        private void OnSaveGitHubTokenClick(object sender, RoutedEventArgs e)
        {
            UpdateService.SaveGitHubToken(GitHubTokenBox.Password);
            UpdateStatusText.Text = "GitHub token yerel olarak kaydedildi.";
        }

        private async void OnCheckUpdatesClick(object sender, RoutedEventArgs e)
        {
            UpdateStatusText.Text = "Kontrol ediliyor...";
            InstallUpdateButton.IsEnabled = false;

            var res = await _updateService.CheckForUpdatesAsync();
            if (!string.IsNullOrEmpty(res.ErrorMessage))
            {
                UpdateStatusText.Text = res.ErrorMessage;
                return;
            }

            if (res.UpdateAvailable)
            {
                _pendingUpdate = res;
                InstallUpdateButton.IsEnabled = !string.IsNullOrEmpty(res.AssetApiUrl);
                UpdateStatusText.Text = $"Yeni sürüm mevcut: v{res.LatestVersion}. Kurmak için 'İndir ve Güncelle'ye basın.";
            }
            else
            {
                UpdateStatusText.Text = "Eklenti güncel (v1.1.1).";
            }
        }

        private async void OnInstallUpdateClick(object sender, RoutedEventArgs e)
        {
            if (_pendingUpdate == null) return;

            InstallUpdateButton.IsEnabled = false;
            UpdateStatusText.Text = "Güncelleme indiriliyor...";

            bool started = await _updateService.DownloadAndInstallUpdateAsync(_pendingUpdate);
            UpdateStatusText.Text = started
                ? "Kurulum başlatıldı! Güncellemenin tamamlanması için SolidWorks'ü kapatıp yeniden açın."
                : "Güncelleme indirilemedi.";
        }
    }
}
