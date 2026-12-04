using System;
using System.Net.Http;
using System.Reflection;
using System.Threading.Tasks;
using Newtonsoft.Json.Linq;

namespace SwAioSoftware.Addin.Services
{
    public sealed class UpdateCheckResult
    {
        public bool UpdateAvailable { get; set; }
        public string LatestVersion { get; set; } = string.Empty;
        public string ReleaseUrl { get; set; } = string.Empty;
    }

    public sealed class UpdateService
    {
        private const string LatestReleaseApi = "https://api.github.com/repos/Kocukcun/SW-AIO-SOFTWARE/releases/latest";

        public async Task<UpdateCheckResult> CheckForUpdatesAsync()
        {
            using var client = new HttpClient();
            client.DefaultRequestHeaders.UserAgent.ParseAdd("SW-AIO-SOFTWARE-Updater");

            try
            {
                string json = await client.GetStringAsync(LatestReleaseApi);
                var obj = JObject.Parse(json);
                string tag = (obj["tag_name"]?.ToString() ?? string.Empty).TrimStart('v', 'V');
                string url = obj["html_url"]?.ToString() ?? string.Empty;

                var current = Assembly.GetExecutingAssembly().GetName().Version;
                if (Version.TryParse(tag, out var latest) && latest > current)
                {
                    return new UpdateCheckResult
                    {
                        UpdateAvailable = true,
                        LatestVersion = tag,
                        ReleaseUrl = url
                    };
                }
            }
            catch
            {
                // Network or private repo without token: fail gracefully
            }

            return new UpdateCheckResult { UpdateAvailable = false };
        }
    }
}
