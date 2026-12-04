using System;
using System.Diagnostics;
using System.IO;

namespace SwAioSoftware.Addin.Services
{
    public sealed class SettingsDeployService
    {
        public string BackupCurrentSolidWorksRegistry(string backupFolder)
        {
            Directory.CreateDirectory(backupFolder);
            string backupFile = Path.Combine(backupFolder, $"SW_Backup_{DateTime.Now:yyyyMMdd_HHmmss}.reg");

            var psi = new ProcessStartInfo
            {
                FileName = "reg.exe",
                Arguments = $"export \"HKCU\\Software\\SolidWorks\" \"{backupFile}\" /y",
                UseShellExecute = false,
                CreateNoWindow = true
            };

            using var proc = Process.Start(psi);
            proc?.WaitForExit();
            return backupFile;
        }

        public bool ImportSldregFile(string sldregPath)
        {
            if (!File.Exists(sldregPath)) return false;

            var psi = new ProcessStartInfo
            {
                FileName = "reg.exe",
                Arguments = $"import \"{sldregPath}\"",
                UseShellExecute = false,
                CreateNoWindow = true
            };

            using var proc = Process.Start(psi);
            proc?.WaitForExit();
            return proc?.ExitCode == 0;
        }
    }
}
