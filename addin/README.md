# OutdoorAds.AddIn

SolidWorks add-in skeleton (C#, .NET Framework 4.8, SOLIDWORKS 2023+).

## Build (Windows)
1. Open `OutdoorAds.AddIn.csproj` in Visual Studio 2022 **as Administrator**.
2. Fix the SolidWorks interop references (`SolidWorks.Interop.sldworks`,
   `swpublished`, `swconst`) to point to `<SW install>\api\redist`.
3. Build; the project registers the COM add-in automatically (`RegisterForComInterop`).
4. Start SolidWorks; the "Outdoor Ads" command group appears.

Not buildable on Linux.

## v1 features
- **BOM & Quote** button: reads solid bodies (part) or components (assembly), maps each
  row to a catalog item (custom property `OA_Code`, else the SolidWorks material name).
- Built-in catalog (~170 materials, hardware, lighting, labor): `OutdoorAds.AddIn/Data/catalog.json`.
  Prices are indicative **placeholders in EUR**. Copy the file to `%AppData%\OutdoorAds\catalog.json`
  and edit it; the user copy overrides the built-in one.
- Currencies: EUR, USD, TRY (rates in the catalog file). Waste, markup and VAT are editable.
- Exports Excel (.xlsx) and PDF with a blank logo area.
- NuGet: Newtonsoft.Json, ClosedXML, PDFsharp (restored by Visual Studio).
