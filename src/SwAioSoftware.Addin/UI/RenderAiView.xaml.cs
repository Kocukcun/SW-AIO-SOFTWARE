using System;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media.Imaging;
using SolidWorks.Interop.sldworks;
using SwAioSoftware.Addin.Services;

namespace SwAioSoftware.Addin.UI
{
    public partial class RenderAiView : UserControl
    {
        private ViewportCaptureService? _captureService;
        private readonly AiRenderService _renderService = new();
        private string? _lastCapturedPath;

        public RenderAiView()
        {
            InitializeComponent();
        }

        public void Initialize(ISldWorks swApp)
        {
            _captureService = new ViewportCaptureService(swApp);
        }

        private void OnCaptureClick(object sender, RoutedEventArgs e)
        {
            if (_captureService == null) return;

            _lastCapturedPath = _captureService.CaptureActiveViewport();
            if (string.IsNullOrEmpty(_lastCapturedPath))
            {
                StatusText.Text = "Aktif bir SolidWorks görünümü yakalanamadı.";
                return;
            }

            var bmp = new BitmapImage();
            bmp.BeginInit();
            bmp.CacheOption = BitmapCacheOption.OnLoad;
            bmp.UriSource = new Uri(_lastCapturedPath);
            bmp.EndInit();
            ViewportPreviewImage.Source = bmp;

            StatusText.Text = "Viewport yakalandı. Prompt girip render alabilirsiniz.";
        }

        private async void OnGenerateRenderClick(object sender, RoutedEventArgs e)
        {
            StatusText.Text = "AI render hazırlanıyor...";
            string preset = (MaterialPresetBox.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? "";

            var result = await _renderService.GenerateRenderAsync(new AiRenderRequest
            {
                SourceImagePath = _lastCapturedPath ?? string.Empty,
                MaterialPreset = preset,
                Prompt = PromptTextBox.Text
            });

            StatusText.Text = result.Message;
        }
    }
}
