# Outdoor Advertising SolidWorks Add-in — Design

## Vision
A commercial, licensable SolidWorks add-in (SWOOD-like) for outdoor advertising
and signage fabricators (channel letters, totems, pylons, light boxes, frames).
Not woodworking-only. The VBA macros in `macros/` are kept as legacy.

## Tech
- C# .NET Framework 4.8, Visual Studio 2022, SOLIDWORKS 2023+
- COM-registered add-in (`ISwAddin`), command tab + task pane (WinForms/WPF)

## v1 scope: BOM, costing, quotation
1. **BOM extraction** – traverse the active part (multi-body cut list) or
   assembly; collect name, material, thickness, dimensions, area, length, qty.
2. **Price database** – JSON file (materials, price per m², per m, per piece, labor rates).
3. **Costing** – material + labor + waste factor + markup -> totals.
4. **Quote output** – Excel (and later PDF) with company branding.
5. **Licensing** – trial period + license key validation (offline-first).

## Later modules
Channel letter generator, profile frames, sheet-metal/ACP unfolding,
DXF + nesting, LED layout and power calculation, hardware library.

## Open questions
Materials and price units, currency and margin rules, quote format and branding,
use of SolidWorks custom properties.

## Roadmap reminders
- **Online license activation** (server-side activation, revocation, seat counts) — add after v1;
  remind the product owner when licensing/release work resumes.
- Obfuscate the release DLL before shipping.
- Customers (e.g. outdoor advertising companies) are just license holders; the product is generic.
