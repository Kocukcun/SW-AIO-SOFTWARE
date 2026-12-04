# Licensing

## Model
- Offline, RSA-2048 signed license file bound to a machine ID (or `*` for any machine).
- Optional expiry date (subscription) or perpetual. `Edition` field reserved for feature tiers.
- 14-day trial starting at first use. Stored in HKCU with an HMAC bound to the machine ID;
  tampering or setting the clock back ends the trial.
- The add-in checks the license when "BOM & Quote" is used; if not usable, the License dialog opens.

## Vendor workflow
1. Once: `LicenseGen keygen` -> keeps `private_key.xml` (secret, git-ignored), prints public key XML.
   Paste the public XML into `addin/OutdoorAds.AddIn/Licensing/PublicKey.cs` and rebuild.
2. Customer opens the add-in License dialog and sends you their **machine ID**.
3. `LicenseGen issue --customer "Gusto Reklam" --machine XXXXX-XXXXX-XXXXX-XXXXX --expires 2027-12-31 --edition Pro`
4. Send the printed key; the customer pastes it into the License dialog (saved to `%AppData%\OutdoorAds\license.lic`).

## Limits
Client-side checks can be bypassed by patching the .NET assembly. Before commercial release,
obfuscate the DLL (e.g. ConfuserEx/Eazfuscator) and consider online activation.
