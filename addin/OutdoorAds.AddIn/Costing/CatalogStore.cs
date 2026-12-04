using System;
using System.IO;
using System.Linq;
using System.Reflection;
using Newtonsoft.Json;
using Newtonsoft.Json.Converters;
using OutdoorAds.AddIn.Core;

namespace OutdoorAds.AddIn.Costing
{
    /// <summary>
    /// Loads the material/price catalog. A user copy in %AppData%\OutdoorAds\catalog.json
    /// overrides the embedded default so prices can be edited without rebuilding.
    /// </summary>
    public static class CatalogStore
    {
        private static readonly JsonSerializerSettings Settings = new JsonSerializerSettings
        {
            Converters = { new StringEnumConverter() },
            ContractResolver = new Newtonsoft.Json.Serialization.CamelCasePropertyNamesContractResolver()
        };

        public static string UserPath =>
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "OutdoorAds", "catalog.json");

        public static CatalogData Load()
        {
            string json;
            if (File.Exists(UserPath)) json = File.ReadAllText(UserPath);
            else
            {
                var asm = Assembly.GetExecutingAssembly();
                string res = asm.GetManifestResourceNames().First(n => n.EndsWith("catalog.json"));
                using (var r = new StreamReader(asm.GetManifestResourceStream(res))) json = r.ReadToEnd();
            }
            return JsonConvert.DeserializeObject<CatalogData>(json, Settings);
        }

        public static void Save(CatalogData data)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(UserPath));
            File.WriteAllText(UserPath, JsonConvert.SerializeObject(data, Formatting.Indented, Settings));
        }
    }
}
