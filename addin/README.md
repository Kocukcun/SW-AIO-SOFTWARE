# OutdoorAds.AddIn

Commercial SolidWorks add-in (C#, .NET Framework 4.8, 64-bit, SOLIDWORKS 2023+) for outdoor advertising and signage fabrication.

## Installation (Windows — No Visual Studio Required)
1. Download the latest `OutdoorAds-AddIn-win-x64` artifact from GitHub Actions.
2. Extract the archive to a permanent folder (e.g., `C:\Program Files\OutdoorAds\`).
3. Right-click `install.bat` and select **Run as administrator**.
4. Restart SOLIDWORKS. The **Outdoor Ads** toolbar/menu will appear.

To uninstall, right-click `uninstall.bat` and select **Run as administrator**.

## Automated Build (CI)
Every push to `main` or `feat/**` runs `.github/workflows/build-addin.yml` on `windows-latest`, builds `addin/OutdoorAds.sln` (`Release | x64`), executes unit tests (`tests/OutdoorAds.Tests`), and publishes the ready-to-install Windows bundle.

## Local Build (Optional)
```bash
dotnet build addin/OutdoorAds.sln -c Release
dotnet test tests/OutdoorAds.Tests/OutdoorAds.Tests.csproj -c Release
```
