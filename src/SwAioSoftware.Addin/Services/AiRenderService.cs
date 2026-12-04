using System;
using System.IO;
using System.Net.Http;
using System.Text;
using System.Threading.Tasks;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;

namespace SwAioSoftware.Addin.Services
{
    public sealed class AiRenderRequest
    {
        public string SourceImagePath { get; set; } = string.Empty;
        public string Prompt { get; set; } = string.Empty;
        public string MaterialPreset { get; set; } = string.Empty;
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
        private static readonly HttpClient Http = new() { Timeout = TimeSpan.FromSeconds(120) };
        private const string GeminiModel = "gemini-2.5-flash-image";

        static AiRenderService()
        {
            System.Net.ServicePointManager.SecurityProtocol |=
                System.Net.SecurityProtocolType.Tls12 | (System.Net.SecurityProtocolType)12288;
        }

        public static string GetConfigPath()
        {
            string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "SwAioSoftware");
            Directory.CreateDirectory(dir);
            return Path.Combine(dir, "config.json");
        }

        public static string LoadApiKey()
        {
            string path = GetConfigPath();
            if (!File.Exists(path)) return string.Empty;
            try
            {
                var obj = JObject.Parse(File.ReadAllText(path));
                return obj["GeminiApiKey"]?.ToString() ?? string.Empty;
            }
            catch
            {
                return string.Empty;
            }
        }

        public static void SaveApiKey(string apiKey)
        {
            string path = GetConfigPath();
            var obj = File.Exists(path) ? JObject.Parse(File.ReadAllText(path)) : new JObject();
            obj["GeminiApiKey"] = apiKey.Trim();
            File.WriteAllText(path, obj.ToString(Formatting.Indented));
        }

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

            string apiKey = string.IsNullOrWhiteSpace(request.ApiKey) ? LoadApiKey() : request.ApiKey.Trim();
            if (string.IsNullOrWhiteSpace(apiKey))
            {
                return new AiRenderResult
                {
                    Success = false,
                    Message = "Gemini API anahtarı bulunamadı. Ayarlar sekmesinden API anahtarınızı kaydedin."
                };
            }

            try
            {
                byte[] imgBytes = File.ReadAllBytes(request.SourceImagePath);
                string base64Img = Convert.ToBase64String(imgBytes);
                string mimeType = request.SourceImagePath.EndsWith(".png", StringComparison.OrdinalIgnoreCase)
                    ? "image/png"
                    : "image/bmp";

                string fullPrompt =
                    "Transform this SolidWorks 3D CAD viewport screenshot into a photorealistic product render. " +
                    "Preserve the exact geometry, proportions, and camera angle. " +
                    $"Material & Finish: {request.MaterialPreset}. " +
                    $"User Details: {request.Prompt}";

                var payload = new
                {
                    contents = new[]
                    {
                        new
                        {
                            parts = new object[]
                            {
                                new { text = fullPrompt },
                                new { inline_data = new { mime_type = mimeType, data = base64Img } }
                            }
                        }
                    },
                    generationConfig = new
                    {
                        responseModalities = new[] { "IMAGE", "TEXT" }
                    }
                };

                string url = $"https://generativelanguage.googleapis.com/v1beta/models/{GeminiModel}:generateContent?key={Uri.EscapeDataString(apiKey)}";
                using var content = new StringContent(JsonConvert.SerializeObject(payload), Encoding.UTF8, "application/json");
                using var resp = await Http.PostAsync(url, content);
                string respJson = await resp.Content.ReadAsStringAsync();

                if (!resp.IsSuccessStatusCode)
                {
                    return new AiRenderResult
                    {
                        Success = false,
                        Message = $"API Hatası ({(int)resp.StatusCode}): {respJson}"
                    };
                }

                var root = JObject.Parse(respJson);
                var parts = root["candidates"]?[0]?["content"]?["parts"] as JArray;
                if (parts != null)
                {
                    foreach (var part in parts)
                    {
                        var inlineData = part["inlineData"] ?? part["inline_data"];
                        string? outBase64 = inlineData?["data"]?.ToString();
                        if (!string.IsNullOrEmpty(outBase64))
                        {
                            string outDir = Path.Combine(Path.GetTempPath(), "SwAioSoftware", "Renders");
                            Directory.CreateDirectory(outDir);
                            string outPath = Path.Combine(outDir, $"render_{DateTime.Now:yyyyMMdd_HHmmss}.png");
                            File.WriteAllBytes(outPath, Convert.FromBase64String(outBase64));

                            return new AiRenderResult
                            {
                                Success = true,
                                OutputImagePath = outPath,
                                Message = "AI Render başarıyla oluşturuldu!"
                            };
                        }
                    }
                }

                return new AiRenderResult
                {
                    Success = false,
                    Message = "API yanıtında görsel verisi bulunamadı."
                };
            }
            catch (Exception ex)
            {
                return new AiRenderResult
                {
                    Success = false,
                    Message = $"Render hatası: {ex.Message}"
                };
            }
        }
    }
}
