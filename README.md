# SolidWorks Things

A collection of SolidWorks macros, add-ins, and automation tools focused on woodworking and furniture manufacturing workflows.

## Tools

| Tool | Type | Target | Description |
| :--- | :--- | :--- | :--- |
| [Minifix & Dowel Hole Generator](macros/minifix-dowel/README.md) | VBA Macro | Multi-Body Part (`.SLDPRT`) | Automatically drills Minifix (Ø15 cam, B=34 mm bolt, Ø8 shaft, Ø10 M6 sleeve) and Ø8×30 mm dowel holes at panel joints. |
| [Adjustable Shelf Pin Hole Generator](macros/shelf-pin/README.md) | VBA Macro | Multi-Body Part (`.SLDPRT`) | Automatically drills System-32 Ø5 mm adjustable shelf pin columns on side panels and Ø5 mm underside retaining stud holes on shelves. |

## Repository Structure

```text
Solidworks-Things/
├── macros/
│   ├── minifix-dowel/
│   │   ├── MinifixDowelMacro.bas
│   │   └── README.md
│   └── shelf-pin/
│       ├── ShelfPinMacro.bas
│       └── README.md
└── README.md
```

## Roadmap

- Multi-body Minifix & Dowel hole automation (VBA Macro)
- Batch joint detection for multi-body woodworking models
- Modular C# SolidWorks Add-in suite (hinges, drawer slides, edge banding, cutlists, CNC/DXF export)
