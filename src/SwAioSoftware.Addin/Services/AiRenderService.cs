using System;
using System.IO;
using System.Net.Http;
using System.Threading.Tasks;

namespace SwAioSoftware.Addin.Services
{
    public sealed class AiRenderRequest
    {
        public string SourceImagePath { get; set; } = string.Empty;
        public string Prompt { get; set; } = string.Empty;
        public string MaterialPreset { get; set; } = string.Empty;
        public string LightingPreset { get; set; } = string.Empty;
        public string ApiKey { get; set; } = string.Empty;
    }

    public sealed class AiRenderResult
    {
        public bool Success { get; set; }
        public string OutputImagePath { get; set; } = string.Empty;
        public string Message { get; set; } = string.Empty;
    }

    public sealed class AiRenderService
    {
        private static readonly HttpClient Http = new();

        public async Task<AiRenderResult> GenerateRenderAsync(AiRenderRequest request)
        {
            if (string.IsNullOrWhiteSpace(request.SourceImagePath) || !File.Exists(request.SourceImagePath))
            {
                return new AiRenderResult
                {
                    Success = false,
                    Message = "Önce SolidWorks viewport görüntüsü yakalanmalıdır."
                };
            }

            if (string.IsNullOrWhiteSpace(request.ApiKey))
            {
                return new AiRenderResult
                {
                    Success = false,
                    Message = "AI Render API anahtarı henüz yapılandırılmadı. Ayarlar sekmesinden ekleyebilirsiniz."
                };
            }

            // Placeholder for Gemini / Imagen / OpenAI image-to-image endpoint call
            await Task.Delay(100);
            return new AiRenderResult
            {
                Success = false,
                Message = "API entegrasyonu bir sonraki adımda bağlanacaktır."
            };
        }
    }
}
