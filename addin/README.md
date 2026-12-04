# OutdoorAds.AddIn

SolidWorks add-in skeleton (C#, .NET Framework 4.8, SOLIDWORKS 2023+).

## Build (Windows)
1. Open `OutdoorAds.AddIn.csproj` in Visual Studio 2022 **as Administrator**.
2. Fix the SolidWorks interop references (`SolidWorks.Interop.sldworks`,
   `swpublished`, `swconst`) to point to `<SW install>\api\redist`.
3. Build; the project registers the COM add-in automatically (`RegisterForComInterop`).
4. Start SolidWorks; the "Outdoor Ads" command group appears.

Not buildable on Linux.
