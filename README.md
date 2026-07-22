# AutoDrawing — SolidWorks 2025 Drawing Automation Macro

Creates a drawing for the **active part document** with one click:

- New drawing from your default drawing template (keeps its sheet size; forces third-angle projection)
- **Smart primary view** (largest bbox face by default) + projected Top/Right + Isometric (HLR), auto-scaled and centered
- Dimensions on orthographic views: import model dims when present (marked-for-drawing + hole-wizard first, then unmarked/all); if none, **Autodimension** (ordinate on plate-like parts, else baseline)
- **Dimension filters**: drop tiny sizes, cross-view value duplicates, optional per-view cap; then **Auto Arrange**
- **Post-dim fit**: if view+dim outlines spill past margins, step down the preferred scale and re-center
- Part custom properties copied to the drawing so title-block `$PRPSHEET:` / `$PRP:` notes populate
- Saves `<PartName>.SLDDRW` next to the part (prompts before overwriting)

Expect ~90% automation: dimension placement is auto-arranged but usually needs a quick manual tidy.

## Usage

1. Open a **part** (`.SLDPRT`) that has been saved to disk.
2. Tools > Macro > Run… > select `AutoDrawing.swp` > runs `Main`.
3. Review the summary dialog (orientation, scale, dimension source/count, filtered count, missing properties).

Requirements: SolidWorks 2025, a default drawing template configured under
System Options > File Locations / Default Templates (or set `TEMPLATE_OVERRIDE` in the config section).

## Configuration

All knobs are constants at the top of `src/AutoDrawing.bas`:

| Constant | Role |
| --- | --- |
| `ORIENT_MODE` | `0` fixed `*Front`; `1` best-face primary (default); `2` current model view as primary |
| `AUTODIM_FALLBACK` | Reference dims when the part has no model dimensions |
| `PLATE_ASPECT_RATIO` / `AUTODIM_ORDINATE_PLATES` | Ordinate autodim for thin parts |
| `FILTER_DIMS` / `MIN_DIM_IN` / `DIM_VALUE_TOL_IN` / `MAX_DIMS_PER_VIEW` | Dimension cleanup |
| `ARRANGE_DIMS` / `ARRANGE_SPACING_IN` | Auto Arrange |
| `FIT_AFTER_DIMS` | Scale-down + re-center after dimensions |
| plus | margins, gap, iso display, overwrite mode, scale table, property map, template |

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
