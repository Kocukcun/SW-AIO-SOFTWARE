# Minifix & Dowel Hole Generator (SolidWorks VBA Macro)

Automatically drills Minifix cam-lock and wooden dowel holes across perpendicular panel joints in a **Multi-Body Part (`.SLDPRT`)**.

## Default Hardware Specification (18 mm Board)

| Feature | Target Panel | Face | Diameter | Depth | Notes |
| :--- | :--- | :--- | :---: | :---: | :--- |
| **Minifix Cam Pocket** | Butt Panel (`BodyA`) | Selected Cam Face | Ø15.0 mm | 13.5 mm | Setback `B = 34.0 mm` from butt edge |
| **Minifix Bolt Shaft** | Butt Panel (`BodyA`) | Contact Butt Edge | Ø6.0 mm | 34.0 mm | Centered on panel thickness (`T / 2`) |
| **Minifix M6 Sleeve** | Host Panel (`BodyB`) | Selected Host Face | Ø10.0 mm | 12.0 mm | For M6 expanding sleeve / bushing |
| **Wooden Dowel (Edge)** | Butt Panel (`BodyA`) | Contact Butt Edge | Ø8.0 mm | 20.0 mm | For Ø8×30 mm dowel (2 mm glue clearance) |
| **Wooden Dowel (Face)** | Host Panel (`BodyB`) | Selected Host Face | Ø8.0 mm | 12.0 mm | Safe depth for 18 mm panels |

> All dimensions and spacing rules are defined as constants at the top of [`MinifixDowelMacro.bas`](MinifixDowelMacro.bas) and can be customized freely.

## Connector Spacing Rules

- **Standard & long joints (`L >= 180 mm`)**:
  - Outer Minifixes placed at `50 mm` from each end of the contact overlap.
  - Intermediate Minifixes added automatically so spacing never exceeds `350 mm`.
  - Paired Ø8 mm dowels placed `32 mm` (System-32) inward from each Minifix.
- **Short joints (`100 mm <= L < 180 mm`)**:
  - Two Minifixes at `37 mm` from each end + one centered dowel (if clearance >= `24 mm`).
- **Narrow joints (`50 mm <= L < 100 mm`)**:
  - Single centered Minifix.

## Installation

1. In SolidWorks, go to **Tools → Macro → New...** and save a new macro (e.g. `MinifixDowel.swp`).
2. In the VBA Editor, go to **File → Import File...** and select `MinifixDowelMacro.bas`.
   - *(Alternatively, remove the default empty module and paste the contents of `MinifixDowelMacro.bas`.)*
3. Press **Ctrl+S** to save the `.swp` macro and close the VBA Editor.
4. *(Optional)* Bind the macro to a toolbar button or keyboard shortcut via **Tools → Customize → Commands → Macro**.

## Usage

1. Open your **Multi-Body Part (`.SLDPRT`)** in SolidWorks.
2. Hold **Ctrl** and select **two planar faces** in this order:
   1. **Butt Panel Cam Face** — the flat face of the panel whose edge butts into the other panel, on the side where you want the **Ø15 mm cam pocket** (typically the hidden/inside face).
   2. **Host Panel Face** — the flat face of the receiving panel that the butt panel meets.
3. Run `MinifixDowelMacro.main`.
4. Review the joint summary dialog (length, thickness, connector count) and click **Yes** to drill all holes.

## Key Implementation Details

- **Strict Body Scoping**: Every `FeatureCut3` uses `UseFeatScope = True` and `UseAutoSelect = False` with the exact target body selected (`Mark = 8`), ensuring cuts never affect neighboring panels.
- **Orientation Independent**: Uses `Sketch.ModelToSketchTransform` to map 3D hole centers into each face's local 2D sketch space, working accurately on horizontal, vertical, or angled panels.
- **Single-Step Undo**: All 5 features per joint (`MF_Cam_*`, `MF_Bolt_*`, `MF_Sleeve_*`, `DW_Edge_*`, `DW_Face_*`) are wrapped in a single undo object (`Ctrl+Z`).
