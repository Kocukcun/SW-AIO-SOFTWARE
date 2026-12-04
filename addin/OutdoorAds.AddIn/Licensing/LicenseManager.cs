using System;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using Microsoft.Win32;
using Newtonsoft.Json;

namespace OutdoorAds.AddIn.Licensing
{
    public enum LicenseState { Licensed, Trial, TrialExpired, LicenseExpired, Invalid }

    public class LicensePayload
    {
        public string Customer { get; set; }
        public string MachineId { get; set; }      // "*" = any machine
        public string Expires { get; set; }        // yyyy-MM-dd, empty = perpetual
        public string Edition { get; set; }        // e.g. "Standard", "Pro"
    }

    public class LicenseStatus
    {
        public LicenseState State { get; set; }
        public int DaysLeft { get; set; }
        public string Message { get; set; }
        public LicensePayload License { get; set; }
        public bool IsUsable => State == LicenseState.Licensed || State == LicenseState.Trial;
    }

    /// <summary>
    /// Offline licensing: RSA-signed license file (payload.signature, both base64) bound to the
    /// machine ID, plus a tamper-evident 14-day trial. Format and key handling are documented
    /// in docs/LICENSING.md.
    /// </summary>
    public static class LicenseManager
    {
        public const int TrialDays = 14;
        private const string RegPath = @"Software\OutdoorAds";

        public static string LicensePath =>
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "OutdoorAds", "license.lic");

        public static LicenseStatus Check()
        {
            if (File.Exists(LicensePath))
            {
                var st = ValidateLicense(File.ReadAllText(LicensePath).Trim());
                if (st.State != LicenseState.Invalid) return st;
                var trial = CheckTrial();
                trial.Message = st.Message + " " + trial.Message;
                return trial;
            }
            return CheckTrial();
        }

        public static LicenseStatus Activate(string licenseText)
        {
            var st = ValidateLicense((licenseText ?? "").Trim());
            if (st.IsUsable)
            {
                Directory.CreateDirectory(Path.GetDirectoryName(LicensePath));
                File.WriteAllText(LicensePath, licenseText.Trim());
            }
            return st;
        }

        public static LicenseStatus ValidateLicense(string text)
        {
            try
            {
                var parts = text.Split('.');
                if (parts.Length != 2) return Bad("Malformed license.");
                byte[] payload = Convert.FromBase64String(parts[0]);
                byte[] sig = Convert.FromBase64String(parts[1]);
                using (var rsa = new RSACryptoServiceProvider())
                {
                    rsa.FromXmlString(PublicKey.Xml);
                    if (!rsa.VerifyData(payload, CryptoConfig.MapNameToOID("SHA256"), sig))
                        return Bad("License signature is invalid.");
                }
                var p = JsonConvert.DeserializeObject<LicensePayload>(Encoding.UTF8.GetString(payload));
                if (p.MachineId != "*" && !string.Equals(p.MachineId, MachineId.Get(), StringComparison.OrdinalIgnoreCase))
                    return Bad("License belongs to a different machine.");
                if (!string.IsNullOrEmpty(p.Expires))
                {
                    var exp = DateTime.ParseExact(p.Expires, "yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture);
                    int left = (int)Math.Ceiling((exp.Date.AddDays(1) - DateTime.Now).TotalDays);
                    if (left <= 0) return new LicenseStatus { State = LicenseState.LicenseExpired, License = p, Message = "License expired on " + p.Expires + "." };
                    return new LicenseStatus { State = LicenseState.Licensed, License = p, DaysLeft = left, Message = "Licensed to " + p.Customer + " until " + p.Expires + "." };
                }
                return new LicenseStatus { State = LicenseState.Licensed, License = p, DaysLeft = int.MaxValue, Message = "Licensed to " + p.Customer + " (perpetual)." };
            }
            catch (Exception ex) { return Bad("License could not be read: " + ex.Message); }
        }

        private static LicenseStatus Bad(string m) => new LicenseStatus { State = LicenseState.Invalid, Message = m };

        // ---- Trial (HKCU, HMAC-protected, clock-rollback detection) ----

        private static string Mac(string data)
        {
            using (var h = new HMACSHA256(Encoding.UTF8.GetBytes("oa-trial|" + MachineId.Get())))
                return Convert.ToBase64String(h.ComputeHash(Encoding.UTF8.GetBytes(data)));
        }

        private static LicenseStatus CheckTrial()
        {
            try
            {
                using (var k = Registry.CurrentUser.CreateSubKey(RegPath))
                {
                    string first = k.GetValue("t0") as string, last = k.GetValue("t1") as string, mac = k.GetValue("tm") as string;
                    DateTime now = DateTime.UtcNow;
                    if (first == null)
                    {
                        Write(k, now, now);
                        return TrialStatus(now, now);
                    }
                    DateTime f, l;
                    if (mac != Mac(first + "|" + last) ||
                        !DateTime.TryParse(first, null, System.Globalization.DateTimeStyles.RoundtripKind, out f) ||
                        !DateTime.TryParse(last, null, System.Globalization.DateTimeStyles.RoundtripKind, out l))
                        return new LicenseStatus { State = LicenseState.TrialExpired, Message = "Trial data was modified. Please activate a license." };
                    if (now < l.AddHours(-24))
                        return new LicenseStatus { State = LicenseState.TrialExpired, Message = "System clock was set back. Please activate a license." };
                    if (now > l) { Write(k, f, now); l = now; }
                    return TrialStatus(f, now);
                }
            }
            catch (Exception ex)
            {
                return new LicenseStatus { State = LicenseState.TrialExpired, Message = "Trial check failed: " + ex.Message };
            }
        }

        private static void Write(RegistryKey k, DateTime first, DateTime last)
        {
            string f = first.ToString("o"), l = last.ToString("o");
            k.SetValue("t0", f); k.SetValue("t1", l); k.SetValue("tm", Mac(f + "|" + l));
        }

        private static LicenseStatus TrialStatus(DateTime first, DateTime now)
        {
            int left = TrialDays - (int)(now - first).TotalDays;
            if (left <= 0) return new LicenseStatus { State = LicenseState.TrialExpired, Message = "Trial period ended. Please activate a license." };
            return new LicenseStatus { State = LicenseState.Trial, DaysLeft = left, Message = "Trial: " + left + " day(s) left." };
        }
    }
}
