using System;
using System.Security.Cryptography;
using System.Text;
using Microsoft.Win32;

namespace OutdoorAds.AddIn.Licensing
{
    /// <summary>Stable per-machine identifier (hash of the Windows MachineGuid).</summary>
    public static class MachineId
    {
        public static string Get()
        {
            string guid = "";
            try
            {
                using (var k = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry64)
                    .OpenSubKey(@"SOFTWARE\Microsoft\Cryptography"))
                    guid = k?.GetValue("MachineGuid") as string ?? "";
            }
            catch { }
            if (guid.Length == 0) guid = Environment.MachineName;
            using (var sha = SHA256.Create())
            {
                var h = sha.ComputeHash(Encoding.UTF8.GetBytes("OutdoorAds|" + guid));
                string hex = BitConverter.ToString(h, 0, 10).Replace("-", "");
                return hex.Substring(0, 5) + "-" + hex.Substring(5, 5) + "-" + hex.Substring(10, 5) + "-" + hex.Substring(15, 5);
            }
        }
    }
}
