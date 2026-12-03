# Layered 1:1 Panel DXF Exporter (SolidWorks VBA Macro)

Automatically detects every wooden panel body (any thickness — `8 mm`, `16 mm`, `18 mm`, `30 mm`, etc.) in a **Multi-Body Part (`.SLDPRT`)** and exports all panels into a **single 1:1 scale, layered AutoCAD R12 DXF** file with **2 views per panel (FRONT + BACK)**, including visible holes, hidden opposite-face holes, and hidden edge (cumba) holes.

## DXF Layer Structure (1:1 Scale, Millimeters)

| Layer | Color (ACI) | Linetype | Contents |
| :--- | :---: | :--- | :--- |
| `CUT_OUTER` | 7 (White/Black) | `CONTINUOUS` | Panel outer cut contour (lines, arcs, tessellated splines) |
| `CUT_INNER` | 5 (Blue) | `CONTINUOUS` | Non-circular inner cutouts / pockets / slots |
| `DRILL_D<dia>_Z<depth>` | 3 (Green) | `CONTINUOUS` | Visible blind holes on the active view face (e.g. `DRILL_D15_Z13.5`, `DRILL_D10_Z12`, `DRILL_D5_Z8.5`) |
| `DRILL_THRU_D<dia>` | 4 (Cyan) | `CONTINUOUS` | Through holes visible on both faces |
| `HIDDEN_FACE_HOLES` | 8 (Gray) | `DASHED` | Blind holes on the opposite face shown as dashed circles |
| `HIDDEN_EDGE_HOLES` | 1 (Red) | `DASHED` | Edge (cumba) holes (e.g. Ø8×34 Minifix bolt, Ø8×20 dowel) projected as dashed rectangles on both Front and Back views |
| `EDGE_DRILL_CENTER` | 6 (Magenta) | `CENTER` | Centerlines for edge (cumba) holes |
| `TEXT_LABELS` | 2 (Yellow) | `CONTINUOUS` | Panel index, body name, `FRONT` / `BACK` tag, auto-detected `L x W x T mm` dimensions, and hole callouts |

## Usage

1. Open your **Multi-Body Part (`.SLDPRT`)** in SolidWorks.
2. Run `PanelDxfExportMacro.main` (no face selection required).
3. The macro writes `<PartName>_Panels.dxf` next to your `.SLDPRT` file (or on your Desktop if the part is unsaved).

## Key Features

- **Automatic Thickness Detection**: Measures the distance between each body's two largest opposing planar faces (`8 mm`, `18 mm`, `30 mm`, or any custom thickness).
- **Split-Cylinder Deduplication**: Merges 180° half-cylinder faces from imported or split geometry so no duplicate holes are exported.
- **Locale-Safe DXF Output**: Always formats decimal numbers with `.` (never `,`), ensuring 100% compatibility on Turkish and European Windows locales.
- **Zero Drawing Template Dependency**: Generates clean AutoCAD R12 (`AC1009`) DXF directly at exact 1:1 mm scale.
