using System;
using System.IO;
using System.Security.Cryptography;
using System.Text;

// Vendor-side license tool. KEEP THE PRIVATE KEY SECRET (never commit it).
//   LicenseGen keygen
//   LicenseGen issue --customer "Gusto Reklam" --machine XXXXX-XXXXX-XXXXX-XXXXX|* [--expires 2027-12-31] [--edition Pro]
static class Program
{
    const string PrivFile = "private_key.xml";

    static int Main(string[] a)
    {
        if (a.Length == 0) { Console.WriteLine("Usage: keygen | issue --customer N --machine ID [--expires yyyy-MM-dd] [--edition E]"); return 1; }
        if (a[0] == "keygen")
        {
            using (var rsa = new RSACryptoServiceProvider(2048))
            {
                File.WriteAllText(PrivFile, rsa.ToXmlString(true));
                Console.WriteLine("Private key saved to " + PrivFile + " (keep secret!). Public key XML for PublicKey.cs:\n");
                Console.WriteLine(rsa.ToXmlString(false));
            }
            return 0;
        }
        if (a[0] == "issue")
        {
            string customer = Arg(a, "--customer"), machine = Arg(a, "--machine") ?? "*";
            string expires = Arg(a, "--expires") ?? "", edition = Arg(a, "--edition") ?? "Standard";
            if (customer == null) { Console.WriteLine("--customer is required"); return 1; }
            string json = "{\"Customer\":" + Q(customer) + ",\"MachineId\":" + Q(machine) +
                          ",\"Expires\":" + Q(expires) + ",\"Edition\":" + Q(edition) + "}";
            byte[] payload = Encoding.UTF8.GetBytes(json);
            using (var rsa = new RSACryptoServiceProvider())
            {
                rsa.FromXmlString(File.ReadAllText(PrivFile));
                byte[] sig = rsa.SignData(payload, CryptoConfig.MapNameToOID("SHA256"));
                Console.WriteLine(Convert.ToBase64String(payload) + "." + Convert.ToBase64String(sig));
            }
            return 0;
        }
        return 1;
    }

    static string Arg(string[] a, string n)
    {
        for (int i = 0; i < a.Length - 1; i++) if (a[i] == n) return a[i + 1];
        return null;
    }
    static string Q(string s) => "\"" + s.Replace("\\", "\\\\").Replace("\"", "\\\"") + "\"";
}
