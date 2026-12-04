using System;
using System.Diagnostics;
using System.IO;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Reflection;
using System.Threading.Tasks;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;

namespace SwAioSoftware.Addin.Services
{
    public sealed class UpdateCheckResult
    {
        public bool UpdateAvailable { get; set; }
        public string LatestVersion { get; set; } = string.Empty;
        public string ReleaseUrl { get; set; } = string.Empty;
        public string AssetApiUrl { get; set; } = string.Empty;
        public string AssetFileName { get; set; } = string.Empty;
        public string ErrorMessage { get; set; } = string.Empty;
    }

    public sealed class UpdateService
    {
        private const string LatestReleaseApi = "https://api.github.com/repos/Kocukcun/SW-AIO-SOFTWARE/releases/latest";

        public static string LoadGitHubToken()
        {
            string path = AiRenderService.GetConfigPath();
            if (!File.Exists(path)) return string.Empty;
            try
            {
                var obj = JObject.Parse(File.ReadAllText(path));
                return obj["GitHubToken"]?.ToString() ?? string.Empty;
            }
            catch
            {
                return string.Empty;
            }
        }

        public static void SaveGitHubToken(string token)
        {
            string path = AiRenderService.GetConfigPath();
            var obj = File.Exists(path) ? JObject.Parse(File.ReadAllText(path)) : new JObject();
            obj["GitHubToken"] = token.Trim();
            File.WriteAllText(path, obj.ToString(Formatting.Indented));
        }

        public async Task<UpdateCheckResult> CheckForUpdatesAsync()
        {
            using var client = CreateClient();

            try
            {
                using var resp = await client.GetAsync(LatestReleaseApi);
                if (!resp.IsSuccessStatusCode)
                {
                    return new UpdateCheckResult
                    {
                        UpdateAvailable = false,
                        ErrorMessage = (int)resp.StatusCode == 404
                            ? "Sürüm bulunamadı (Private repo için Ayarlar'a GitHub Token girin)."
                            : $"Kontrol hatası: HTTP {(int)resp.StatusCode}"
                    };
                }

                string json = await resp.Content.ReadAsStringAsync();
                var obj = JObject.Parse(json);
                string tag = (obj["tag_name"]?.ToString() ?? string.Empty).TrimStart('v', 'V');
                string url = obj["html_url"]?.ToString() ?? string.Empty;

                string assetApiUrl = string.Empty;
                string assetName = string.Empty;
                if (obj["assets"] is JArray assets)
                {
                    foreach (var a in assets)
                    {
                        string name = a["name"]?.ToString() ?? string.Empty;
                        if (name.EndsWith(".exe", StringComparison.OrdinalIgnoreCase))
                        {
                            assetApiUrl = a["url"]?.ToString() ?? string.Empty;
                            assetName = name;
                            break;
                        }
                    }
                }

                var current = Assembly.GetExecutingAssembly().GetName().Version;
                if (Version.TryParse(tag, out var latest) && latest > current)
                {
                    return new UpdateCheckResult
                    {
                        UpdateAvailable = true,
                        LatestVersion = tag,
                        ReleaseUrl = url,
                        AssetApiUrl = assetApiUrl,
                        AssetFileName = assetName
                    };
                }

                return new UpdateCheckResult
                {
                    UpdateAvailable = false,
                    LatestVersion = tag
                };
            }
            catch (Exception ex)
            {
                string detail = ex.InnerException != null ? $"{ex.Message} ({ex.InnerException.Message})" : ex.Message;
                return new UpdateCheckResult
                {
                    UpdateAvailable = false,
                    ErrorMessage = $"Bağlantı hatası: {detail}"
                };
            }
        }

        public async Task<bool> DownloadAndInstallUpdateAsync(UpdateCheckResult update)
        {
            if (string.IsNullOrEmpty(update.AssetApiUrl)) return false;

            using var client = CreateClient();
            client.DefaultRequestHeaders.Accept.Clear();
            client.DefaultRequestHeaders.Accept.Add(new MediaTypeWithQualityHeaderValue("application/octet-stream"));

            string tempDir = Path.Combine(Path.GetTempPath(), "SwAioSoftware", "Updates");
            Directory.CreateDirectory(tempDir);
            string installerPath = Path.Combine(tempDir, string.IsNullOrEmpty(update.AssetFileName) ? "SW-AIO-SOFTWARE_Setup.exe" : update.AssetFileName);

            using var resp = await client.GetAsync(update.AssetApiUrl);
            if (!resp.IsSuccessStatusCode) return false;

            byte[] bytes = await resp.Content.ReadAsByteArrayAsync();
            File.WriteAllBytes(installerPath, bytes);

            Process.Start(new ProcessStartInfo
            {
                FileName = installerPath,
                Arguments = "/SILENT /NORESTART",
                UseShellExecute = true
            });

            return true;
        }

        private static HttpClient CreateClient()
        {
            System.Net.ServicePointManager.SecurityProtocol |=
                System.Net.SecurityProtocolType.Tls12 | (System.Net.SecurityProtocolType)12288;

            var client = new HttpClient { Timeout = TimeSpan.FromSeconds(60) };
            client.DefaultRequestHeaders.UserAgent.ParseAdd("SW-AIO-SOFTWARE-Updater");

            string token = LoadGitHubToken();
            if (!string.IsNullOrWhiteSpace(token))
            {
                client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", token);
            }

            return client;
        }
    }
}
