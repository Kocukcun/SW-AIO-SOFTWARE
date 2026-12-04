using System;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media.Imaging;
using Microsoft.Win32;
using SolidWorks.Interop.sldworks;
using SwAioSoftware.Addin.Services;

namespace SwAioSoftware.Addin.UI
{
    public partial class RenderAiView : UserControl
    {
        private ViewportCaptureService? _captureService;
        private readonly AiRenderService _renderService = new();
        private string? _lastCapturedPath;
        private string? _lastRenderedPath;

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

            ViewportPreviewImage.Source = LoadBitmap(_lastCapturedPath!);
            StatusText.Text = "Viewport yakalandı. Prompt girip render alabilirsiniz.";
        }

        private async void OnGenerateRenderClick(object sender, RoutedEventArgs e)
        {
            StatusText.Text = "AI render oluşturuluyor, lütfen bekleyin...";
            SaveRenderButton.IsEnabled = false;
            string preset = (MaterialPresetBox.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? "";

            var result = await _renderService.GenerateRenderAsync(new AiRenderRequest
            {
                SourceImagePath = _lastCapturedPath ?? string.Empty,
                MaterialPreset = preset,
                Prompt = PromptTextBox.Text
            });

            if (result.Success && File.Exists(result.OutputImagePath))
            {
                _lastRenderedPath = result.OutputImagePath;
                RenderOutputImage.Source = LoadBitmap(_lastRenderedPath);
                SaveRenderButton.IsEnabled = true;
            }

            StatusText.Text = result.Message;
        }

        private void OnSaveRenderClick(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrEmpty(_lastRenderedPath) || !File.Exists(_lastRenderedPath)) return;

            var dlg = new SaveFileDialog
            {
                Filter = "PNG Görsel (*.png)|*.png",
                FileName = $"RenderAISW_{DateTime.Now:yyyyMMdd_HHmmss}.png"
            };

            if (dlg.ShowDialog() == true)
            {
                File.Copy(_lastRenderedPath, dlg.FileName, true);
                StatusText.Text = $"Kaydedildi: {dlg.FileName}";
            }
        }

        private static BitmapImage LoadBitmap(string path)
        {
            var bmp = new BitmapImage();
            bmp.BeginInit();
            bmp.CacheOption = BitmapCacheOption.OnLoad;
            bmp.UriSource = new Uri(path);
            bmp.EndInit();
            return bmp;
        }
    }
}
