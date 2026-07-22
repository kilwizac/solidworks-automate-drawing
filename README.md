# AutoDrawing

**One-click SolidWorks drawings for parts.**

Open a part, run the macro, and get a drawing with standard views, a sensible scale, dimensions, and title-block properties filled in — saved next to the part.

Built for **SolidWorks 2025**. Parts only (`.SLDPRT`), not assemblies.

---

## What you get

| Step | Result |
| --- | --- |
| **Views** | Front, Top, Right, and Isometric on your drawing template (third-angle), spaced apart on a clean grid so views and dimensions never overlap |
| **Orientation** | Picks the largest face of the part as the main view (so plates and blocks look right) |
| **Scale** | Chooses a standard scale that fits the sheet, shrinks it if dimensions overflow, and grows it to fill the sheet when there's room |
| **Dimensions** | Pulls model dimensions when they exist; otherwise creates drawing dimensions automatically |
| **Cleanup** | Removes tiny/duplicate dims, caps clutter, and auto-arranges what’s left |
| **Title block** | If your template has no border/title block, the matching standard sheet format is loaded automatically; common part properties (part number, description, material, etc.) are copied onto the drawing |
| **Save** | Writes `YourPart.SLDDRW` beside the part (asks before overwriting) |

This is meant to get you to **~90% done**. Expect a quick pass to tidy dimensions and check the title block — not a fully hands-off release drawing every time.

---

## Quick start

### Requirements

- SolidWorks 2025  
- A **saved** part open (the drawing is stored next to the part file)  
- A default drawing template set in  
  **Tools → Options → System Options → Default Templates**  
  (or point the macro at a specific `.drwdot` — see [Customize](#customize))

### Run it

1. Open and save your part.
2. **Tools → Macro → Run…**
3. Select `AutoDrawing.swp` in this folder.
4. Read the summary popup (scale, how many dimensions, missing properties).
5. Tidy the drawing if needed, then use it as usual.

If you only have the source (no `.swp` yet), build it once — see [Build the macro file](#build-the-macro-file).

---

## What the summary means

After a run you’ll see something like:

- **Orientation** — which face was used as the main view  
- **Sheet scale** — final scale after fitting  
- **Dimensions** — count and source (`model…` vs `autodim…`)  
- **Filtered out** — dims removed as too small, duplicate, or over the per-view limit  
- **Missing part properties** — title-block fields the part didn’t have  
- **Saved** — path of the new drawing (or why it wasn’t saved)

---

## Customize

Options live as constants at the top of `src/AutoDrawing.bas`. Edit that file, rebuild the `.swp`, and re-run.

**Common ones:**

| Setting | What it does | Default |
| --- | --- | --- |
| `ORIENT_MODE` | `0` = always model Front · `1` = largest face · `2` = whatever view you’re looking at on the part | `1` |
| `AUTODIM_FALLBACK` | Create drawing dims if the part has no model dims | On |
| `FILTER_DIMS` | Drop tiny/duplicate dims and cap how many per view | On |
| `MIN_DIM_IN` | Ignore dims smaller than this (inches) | `0.05` |
| `MAX_DIMS_PER_VIEW` | Max dims kept on each view (`0` = no limit) | `12` |
| `ARRANGE_DIMS` | Auto-arrange dimension layout | On |
| `FIT_AFTER_DIMS` | Shrink scale if dims run off the sheet | On |
| `GROW_SCALE_TO_FIT` | Grow scale to fill the sheet when there's room to spare | On |
| `SPACE_OUT_VIEWS` | Re-space views from their real outlines (dims included) so they never overlap | On |
| `TEMPLATE_OVERRIDE` | Full path to a `.drwdot` (blank = system default) | blank |
| `SHEET_FORMAT_OVERRIDE` | Full path to a `.slddrt` border/title block (blank = auto-find one matching the sheet size) | blank |
| `OVERWRITE_MODE` | `0` ask · `1` overwrite · `2` don’t save if file exists | `0` |
| `PROP_MAP` | Which part custom properties to copy | Part number, description, rev, material, … |
| `MARGIN_*` / `GAP_IN` | Sheet margins and space between views (inches) | `0.5` / `2.0` bottom / `1.0` gap |

Thinner “plate-like” parts can use ordinate-style autodim (`PLATE_ASPECT_RATIO`, `AUTODIM_ORDINATE_PLATES`).

---

## Build the macro file

Git stores the readable source (`src/AutoDrawing.bas`). SolidWorks runs a binary macro (`.swp`), which you build locally:

1. In SolidWorks: **Tools → Macro → New…**  
2. Save as `AutoDrawing.swp` in this repo folder.  
3. In the VBA editor: delete the empty default module.  
4. **File → Import File…** → choose `src\AutoDrawing.bas`.  
5. Save (Ctrl+S) and close.

### If you edit inside SolidWorks

Export before committing so Git stays in sync:

1. VBA editor → right-click the `AutoDrawing` module → **Export File…**  
2. Overwrite `src\AutoDrawing.bas`.  
3. Commit that file.

---

## Repo layout

```
├── README.md
├── src/
│   └── AutoDrawing.bas   ← source of truth (edit / commit this)
└── AutoDrawing.swp       ← run this in SolidWorks (not in Git)
```

---

## Limits (on purpose)

- **Parts only** — not assemblies, weldments BOMs, or ballooned drawings  
- **No center marks / centerlines** yet  
- **No PDF/DXF export** yet  
- Dimension placement is improved automatically but still often needs a human eye  

Contributions and issue reports welcome.
