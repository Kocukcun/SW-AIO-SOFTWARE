# Adjustable Shelf Pin Hole Generator (SolidWorks VBA Macro)

Automatically drills System-32 adjustable shelf support pin holes on a vertical side panel and matching anti-slip retaining stud holes on the underside of an adjustable shelf inside a **Multi-Body Part (`.SLDPRT`)**.

## Default Hardware Specification (Locking Shelf Support Pin)

| Feature | Target Panel | Face | Diameter | Depth | Positioning |
| :--- | :--- | :--- | :---: | :---: | :--- |
| **Side Panel Pin Holes** | Side Panel (`SideBody`) | Selected Inner Face | Ø5.0 mm | 8.5 mm | For 7.3 mm peg (safe for double-sided 18 mm middle dividers). Center is `1.0 mm` below shelf bottom face, patterned at `32.0 mm` System-32 pitch (`2` steps above + nominal + `2` steps below). |
| **Shelf Retaining Holes** | Adjustable Shelf (`ShelfBody`) | Selected Bottom Face | Ø5.0 mm | 7.0 mm | For Ø4.8 × 5.0 mm locking stud. Center setback is `10.0 mm` from the side panel inner face. |

> All dimensions, setback, and adjustment step counts (`STEPS_ABOVE`, `STEPS_BELOW`, `STEP_PITCH_MM`) are defined as constants at the top of [`ShelfPinMacro.bas`](ShelfPinMacro.bas).

## Usage

1. Open your **Multi-Body Part (`.SLDPRT`)** in SolidWorks.
2. Hold **Ctrl** and select **two planar faces** in this order:
   1. **Shelf Bottom Face** — the underside flat face of the adjustable shelf (where the Ø5 mm × 7 mm retaining stud holes go).
   2. **Side Panel Inner Face** — the vertical flat face of the side panel / divider (where the Ø5 mm × 8.5 mm adjustable pin columns go).
3. Run `ShelfPinMacro.main`.
4. Confirm the summary dialog to drill all holes.

## Key Implementation Details

- **Clearance Gap Friendly**: Works whether the shelf is modeled flush (`0 mm` gap) or with a side clearance gap up to `3.0 mm`.
- **Automatic Bounds Clamping**: Adjustment holes that would fall within `25 mm` of the top or bottom edge of the side panel are automatically omitted.
- **Imported / B-Spline Face Support**: Handles both analytic planes and flat B-spline surfaces from imported, split, or move-face geometry, with automatic 3-vertex reference plane fallback.
- **Strict Body Scoping & Single-Step Undo**: Cuts are strictly scoped to `SideBody` or `ShelfBody` (`Mark = 8`) and wrapped in a single `Ctrl+Z` undo object.
