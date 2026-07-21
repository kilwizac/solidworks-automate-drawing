# AutoDrawing — SolidWorks 2025 Drawing Automation Macro

Creates a drawing for the **active part document** with one click:

- New drawing from your default drawing template (keeps its sheet size; forces third-angle projection)
- Front, Top, Right + Isometric (HLR) views, auto-scaled to a standard scale and centered on the sheet
- Model dimensions (marked for drawing) inserted into Front → Top → Right, deduplicated, auto-arranged
- Part custom properties copied to the drawing so title-block `$PRPSHEET:` / `$PRP:` notes populate
- Saves `<PartName>.SLDDRW` next to the part (prompts before overwriting)

Expect ~90% automation: dimension placement is auto-arranged but usually needs a quick manual tidy.

## Usage

1. Open a **part** (`.SLDPRT`) that has been saved to disk.
2. Tools > Macro > Run… > select `AutoDrawing.swp` > runs `Main`.
3. Review the summary dialog (scale chosen, dimensions inserted, any missing properties).

Requirements: SolidWorks 2025, a default drawing template configured under
System Options > File Locations / Default Templates (or set `TEMPLATE_OVERRIDE` in the config section).

## Configuration

All knobs are constants at the top of `src/AutoDrawing.bas`: paper size, margins, view gap,
iso shaded vs HLR, overwrite behavior (prompt/overwrite/skip), preferred scale table, and the
list of custom properties copied to the drawing.

## Building the `.swp` from source

Git tracks only the text source (`src/AutoDrawing.bas`); the binary `.swp` is gitignored and built locally:

1. In SolidWorks: Tools > Macro > New… > save as `AutoDrawing.swp` in the repo root.
2. In the VBA IDE that opens: delete the default module, then File > Import File… > `src\AutoDrawing.bas`.
3. Save (Ctrl+S) and close the IDE.

## Exporting changes back to git

If you edit the macro inside the VBA IDE, export before committing:

1. In the VBA IDE: right-click the `AutoDrawing` module > Export File… > overwrite `src\AutoDrawing.bas`.
2. Commit the `.bas` diff.

## Repo layout

```
├── README.md
├── src/
│   └── AutoDrawing.bas   # single-module source of truth
└── AutoDrawing.swp       # local build artifact (gitignored)
```
