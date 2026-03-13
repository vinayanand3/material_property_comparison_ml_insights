
# NX Screenshot & PowerPoint Automation — README

This repository contains two Python scripts that work together to automate NX (Siemens NX) screenshot generation

- **NX_screenshots_Vehicle_level.py** — Vehicle-level capture with an *always-show reference component* enabled by default and a custom file-naming tweak for singles.  
- **NX_screenshots_Component_level.py** — Component-level capture (same engine) with reference off by default and standard naming.  

> Tested with NX 2306+ APIs (`NXOpen`).

---

## 1) Prerequisites

### A. For the NX Screenshot scripts
- Siemens **NX 2306 or newer** with Python-enabled journaling (`NXOpen`).
- Permission to run journals in your NX environment.
- An **assembly Work Part** open in NX.
- A CSV file named `parts.csv` in the same folder as the script(s). The CSV must contain a header column **`Part Identifier`** listing the identifiers you want to capture.


## 2) Folder Layout (recommended)

```
project/
├─ NX_screenshots_Vehicle_level.py
├─ NX_screenshots_Component_level.py
├─ adding CAD images to presentation.py
├─ parts.csv                     # input list for NX scripts
├─ NX screenshots/               # output folder (auto-created)
│  ├─ <images>.png
├─ NX screenshots structured/    # optional mirrored export for future automation
│  └─ <source-row-key>/
│     ├─ ISO.png
│     ├─ LH.png
│     ├─ RH.png
│     └─ manifest.json
└─ <your-presentation>.pptx
```

Both NX screenshot scripts write images to `NX screenshots/` by default. They also mirror successful captures into `NX screenshots structured/` for future structured PowerPoint automation. You can optionally redirect both output folders beside the Work Part by toggling a flag (see Advanced Controls).

---

## 3) Running the NX Screenshot Scripts (inside NX)

**Where to run:** Open NX, load your assembly as the Work Part, then run the Python journal.

**Steps:**
1. Make sure `parts.csv` is beside the script. The CSV must contain a column header exactly **`Part Identifier`** (case-insensitive check is handled internally, but keep the header as shown for clarity). One identifier per row. Examples of valid values: `74366 6RR0A`, `74332/3 6RR0A` (shorthand is supported and expands to two identifiers).  
2. In NX, run `Tools ► Journal ► Play` and select `NX_screenshots_Vehicle_level.py` **or** `NX_screenshots_Component_level.py`.
3. The script will isolate the matching component(s), set the view to **Isometric** (if available), and try multiple export methods (Studio, Gateway, UF_DISP) until a PNG is actually written. Images are saved in `NX screenshots/`. A run log and a summary CSV are also produced.

### Vehicle-level vs Component-level
- **Vehicle-level** defaults: always-show reference component is **ON** and its subtree included; single-part filenames add an **extra underscore** between the first two tokens when there is **no `/`** in the identifier; combined (two-part shorthand) captures append `_ISO` to the filename.  
- **Component-level** defaults: reference component **OFF**; standard naming for single captures.

**Outputs you should see:**
- `NX screenshots/<safe_name>.png` (unique-suffixed if a name already exists)
- `NX screenshots structured/<source-row-key>/ISO.png|LH.png|RH.png` (mirrored structured export when a slot is available)
- `NX screenshots structured/<source-row-key>/manifest.json` (records which slot file came from which part identifier and capture method)
- `nx_screenshot_summary.csv` (status, capture method, output PNG per row)
- Optional log at `C:\Temp\nx_screenshots.log`

### Structured export meaning
- The structured folder is based on the original `Part Identifier` row from `parts.csv`, sanitized into a folder-safe key.
- `ISO.png` is used for combined or isometric context captures.
- `LH.png` and `RH.png` are used for left-hand and right-hand slot mapping when a shorthand row expands into two identifiers.
- If a slot is not produced for a row, that file is simply absent and the `manifest.json` shows what was created.

---

## 4) Running the PowerPoint Inserter (from a terminal)

**Where to run:** In a regular Python 3 environment (PowerPoint does not need to be open).

```bash
python "adding CAD images to presentation.py" \
  --in "<your-presentation>.pptx" \
  --out "<your-presentation>-updated.pptx" \
  --imgdir "NX screenshots" \
  --header "Nissan Part #" \
  --single-target LH \
  --log-level INFO
```


## 5) CSV Rules & Identifier Parsing

- **Required column:** `Part Identifier`.  
- **Shorthand:** `BASE/SUFFIX rest…` expands to two identifiers by replacing the trailing digits of `BASE` with `SUFFIX` (e.g., `74332/3 6RR0A` → `74332 6RR0A`, `74333 6RR0A`).  
- **Name fallback:** If attributes don’t match, the scripts can match by name-contains (configurable).  
- **Filenames:** Invalid characters are replaced by `_`; a uniqueness suffix (`_1`, `_2`, …) is added automatically when needed. Vehicle-level singles add an extra underscore when there is no `/` in the original.

---

## 6) Advanced Controls (edit constants at the top of the NX scripts)

- **USE_WORK_PART_DIR**: `False` → write to the script folder; `True` → write beside the Work Part (`…/NX screenshots`).
- **STRUCTURED_EXPORT_ENABLED**: `True` → also mirror successful captures into `…/NX screenshots structured`.
- **ALWAYS_SHOW_IDENTIFIER / ALWAYS_SHOW_INCLUDE_SUBTREE**: Select and include a reference component (vehicle-level script enables this by default; component-level leaves it blank).
- **ORIENT_TO_ISO**, **FORCE_SHADED_WITH_EDGES**: Control view and display style.
- **IMG_WIDTH, IMG_HEIGHT**: Set image resolution.
- **ACTIVE_ARRANGEMENT_NAME**: (optional) activate a named arrangement before capture.
- **LOG_TO_FILE**, **LOG_PATH**, **VERBOSE_DEBUG**: Logging controls.

---

## 7) Troubleshooting

- **No images written:** Check `C:\Temp\nx_screenshots.log`. The script attempts Studio → Gateway → UF_DISP. If all three report success but no file appears, verify file-system permissions and that your NX build exposes these APIs.
- **Parts not found:** Ensure your components carry an attribute like `Part Identifier`, `PartIdentifier`, `Part ID`, `PartNumber`, or `Part_Number` with values matching the CSV (case-insensitive, whitespace-normalized). Name-contains fallback can help.

---

## 8) Minimal Quick Start

1) In NX, open your assembly and run **NX_screenshots_Vehicle_level.py**. Confirm `NX screenshots/` gets populated with PNGs.  

---

## 9) License / Notes

These journals depend on Siemens NX APIs (`NXOpen`) at runtime.
