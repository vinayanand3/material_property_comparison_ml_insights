# Codebase Context

This file is a working map of the current application so future debugging can start from the right mental model instead of re-reading the whole repo.

It focuses on:
- what the current app does
- how each tab maps to backend code
- what files and folder contracts matter
- how CAD screenshots and generated plots are copied into PowerPoint

## 1. Current App Shape

The active desktop app is a `pywebview` shell around an HTML/JS frontend.

Primary runtime flow:
- [`app.py`](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/app.py)
  - creates a `pywebview` window
  - loads [`web/index.html`](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/web/index.html)
  - attaches an `API` instance as `js_api`
- [`api.py`](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/api.py)
  - is the Python bridge exposed to JS as `window.pywebview.api.*`
  - opens file/folder dialogs
  - starts background worker threads for long-running tasks
  - forwards logs, progress, errors, and completion events back to JS
- [`web/js/app.js`](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/web/js/app.js)
  - owns tab switching, form collection, button states, console UI, and toast notifications
  - does not do engineering calculations
- [`logic/`](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/logic)
  - contains the real processing logic for analysis and PowerPoint automation

Legacy Tkinter UI still exists under [`gui/`](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/gui), but the active product path is the `pywebview` app.

## 2. How UI Events Reach Python

Frontend pattern:
- user fills fields in [`web/index.html`](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/web/index.html)
- click handlers call JS functions in [`web/js/app.js`](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/web/js/app.js)
- JS validates input and calls a matching method in [`api.py`](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/api.py)
- `api.py` starts a daemon thread for the workflow
- Python pushes events back via `window.evaluate_js("window.__pyEvent(...)")`
- JS `handlePyEvent()` updates:
  - progress bars
  - status text
  - console output
  - success/warning/error toast messages

Event types emitted by Python:
- `progress`
- `log`
- `table`
- `done`
- `error`

## 3. Tab-to-Backend Map

### Excel to Slides

UI:
- Tab id: `excel`
- JS entry: `runExcelToPpt()`
- Python entry: `API.run_excel_to_ppt()`
- Backend logic: [`logic/excel_to_ppt.py`](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/logic/excel_to_ppt.py)

What it does:
- reads one Excel file
- opens one PowerPoint template
- finds the first table on the template slide
- creates one output slide per Excel row
- copies all non-table shapes from the template slide
- copies the table and fills the first empty data row

Output:
- `<excel_stem>_updated.pptx` in the same folder as the Excel file

Important behavior:
- requires the Excel column count to match the template table column count
- only uses the first slide of the template as the source layout

### Mechanical

UI:
- Tab id: `mechanical`
- JS entries:
  - `runMechanicalBoxplots()`
  - `runMechanicalLineGraphs()`
- Python entries:
  - `API.run_mechanical_boxplots()`
  - `API.run_mechanical_linegraphs()`
- Backend logic: [`logic/mechanical_properties.py`](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/logic/mechanical_properties.py)

What it does:
- reads all `.xlsx` files in a selected folder
- normalizes/measures these canonical fields:
  - `Thickness (mm)`
  - `YP (MPa)`
  - `TS (MPa)`
  - `El %`
- applies thickness filtering:
  - `Thickness >= min`
  - `Thickness < max`
- computes process scores using:
  - in-spec fraction
  - centering relative to spec bounds
  - stability from IQR
- optionally uses a caret file (`^` in filename) as the reference process
- normalizes scores so the caret process becomes `ProcessScore = 1.0` and `QualityIndex = 100`
- writes ranking CSVs and plot images

Mechanical output folder contract:
- output folder is created directly under the selected Mechanical root
- folder name format:

```text
<selected_root>/<Grade>_<Current Process Path or Current_process>_<Thickness Range>/
```

Example:

```text
SP121_Process-A_0.7-0.9
```

Artifacts written there:
- `process_ranking.csv`
- `process_ranking_details.csv`
- `boxplot_YP_(MPa).png`
- `boxplot_TS_(MPa).png`
- `boxplot_El_%.png`
- `summary_table.png`
- `linegraph_*.png`

Why this matters:
- the Copy Boxplots tab depends on this folder contract

### Chemistry

UI:
- Tab id: `chemistry`
- JS entries:
  - `runChemBoxplots()`
  - `runChemStatlines()`
  - `runChemSummary()`
- Python entries:
  - `API.run_chemistry_boxplots()`
  - `API.run_chemistry_statlines()`
  - `API.run_chemistry_summary()`
- Backend logic: [`logic/chemistry_comparison.py`](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/logic/chemistry_comparison.py)

What it does:
- reads all `.xlsx` files in a folder
- expects chemistry columns:
  - `c`
  - `si`
  - `mn`
  - `p`
  - `s`
- computes:

```text
ceq = c + si/30 + mn/20 + 2*p + 4*s
```

Outputs:
- `chemical_boxplot_C.png`
- `chemical_boxplot_Si.png`
- `chemical_boxplot_Mn.png`
- `chemical_boxplot_P.png`
- `chemical_boxplot_S.png`
- `chemical_boxplot_Ceq.png`
- `statlines_c.png`
- `statlines_si.png`
- `statlines_mn.png`
- `statlines_p.png`
- `statlines_s.png`
- `statlines_ceq.png`
- `chemical_summary_table.png`

### Copy CAD to Slides

UI:
- Tab id: `cad`
- JS entry: `runCopyCad()`
- Python entry: `API.run_copy_cad()`
- Backend logic: [`logic/Copy_CAD_to_presentation.py`](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/logic/Copy_CAD_to_presentation.py)

What it does:
- opens an input presentation
- finds a table column with header `Part Number`
- parses each non-empty part-number cell
- matches those values to CAD screenshot files
- inserts screenshots into slide placeholders named or labeled `ISO`, `LH`, and `RH`

Output:
- `<pptx_stem>_inserted_cad.pptx`

### Copy Boxplots to Slides

UI:
- Tab id: `boxplots`
- JS entry: `runCopyBoxplots()`
- Python entry: `API.run_copy_boxplots()`
- Backend logic: [`logic/copy_boxplots_to_ppt_updated.py`](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/logic/copy_boxplots_to_ppt_updated.py)

What it does:
- opens an input presentation
- reads one data row from a slide table
- resolves a Mechanical output folder using:
  - `Applied NES Grade`
  - `Part Thickness (mm)`
  - `Current` or `Current Process Path`
- inserts:
  - yield boxplot
  - tensile boxplot
  - elongation boxplot
  - summary table image

Output:
- `<pptx_stem>_inserted_boxplots.pptx`

### ML Insights

UI:
- Tab id: `ml`
- JS entry: `runMlInsights()`
- Python entry: `API.run_ml_insights()`
- Backend logic: [`logic/ml_insights.py`](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/logic/ml_insights.py)

What it does:
- reuses Mechanical and Chemistry pipelines to build per-process features
- reuses Mechanical scoring to produce the target `QualityIndex`
- trains a `RandomForestRegressor`
- writes dataset, predictions, feature importance, and metrics files

Outputs:
- `ml_dataset.csv`
- `ml_predictions.csv`
- `ml_feature_importance.csv`
- `ml_metrics.json`

## 4. Screenshot and Image Copying to PowerPoint

There are two different PowerPoint insertion workflows:
- CAD screenshot insertion
- analysis image insertion

They are independent and use different matching logic.

### 4.1 CAD Screenshot Copying

Main file:
- [`logic/Copy_CAD_to_presentation.py`](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/logic/Copy_CAD_to_presentation.py)

#### CAD input model

The script expects:
- an input `.pptx`
- an image folder
- a slide table with a header matching `Part Number`
- named or visibly labeled placeholders:
  - `ISO`
  - `LH`
  - `RH`

#### CAD matching pipeline

For each slide:
1. find the table column that matches the target header
2. collect eligible placeholders from the slide
3. scan each non-empty data row in the table
4. try structured CAD row matching first
5. then try part-number expansion and filename matching
6. plan insertions by target placeholder
7. insert at most one image per target placeholder

#### Structured CAD mode

The script first tries a structured lookup near the selected image directory:
- selected folder itself
- sibling folder named `NX screenshots structured`

Each row folder can contain:
- `manifest.json`
- slot images like `ISO.png`, `LH.png`, `RH.png`

If a row folder matches:
- by sanitized row key
- or by normalized `source_row`

then its slot images are planned directly.

This is the highest-priority matching mode.

#### Flat image matching mode

If structured mode does not fully cover the row, the script falls back to image filename matching.

Indexes built from the top level of the image folder:
- raw stem index
- normalized stem index

Normalization details:
- lowercasing
- removing non-alphanumeric characters
- trailing `ISO` token stripped for normalized matching

#### Part-number parsing behavior

Function:
- `parse_part_cell_text()`

Examples:
- `74332/3 6RR0A`
  - expands to:
    - `74332 6RR0A` -> `RH`
    - `74333 6RR0A` -> `LH`
- `74366 6RR0A`
  - becomes a single target using default target `LH`

This means slash-pairs are treated differently from single part numbers.

#### ISO routing behavior

Important current logic:
- if an ISO placeholder exists, the script may separately plan an ISO image for a row
- ISO-specific file matching prefers image stems containing `ISO`
- for `LH`/`RH`, the script tries to avoid using ISO images unless no non-ISO variant exists
- for non-`LH`/`RH` cases, ISO variants can be preferred

This area is one of the most complex parts of the code and is a likely bug surface.

#### Placeholder resolution behavior

Function:
- `get_placeholder_by_name()`

Lookup order:
1. exact `shape.name`
2. visible placeholder text

Label behavior:
- `ISO` matches exact or containing text like `ISO View`
- `LH` and `RH` require exact label match

#### Actual insertion behavior

Function:
- `insert_image_into_placeholder()`

Insertion rules:
- if the target is a picture placeholder:
  - use `insert_picture()`
  - resize and center while preserving aspect ratio
- otherwise:
  - overlay the image on top of the placeholder bounds
  - clear placeholder text
  - remove the original placeholder when possible

This means bugs can come from:
- placeholder discovery
- plan generation
- image matching
- insertion path A vs B
- removal of original placeholders

### 4.2 Boxplot / Summary Copying

Main file:
- [`logic/copy_boxplots_to_ppt_updated.py`](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/logic/copy_boxplots_to_ppt_updated.py)

#### Slide table contract

Expected headers:
- `Applied NES Grade`
- `Part Thickness (mm)`
- `Current`

Also supported:
- `Current Process Path`

Behavior:
- the script uses the first complete data row found on the slide
- blank current values are treated as `Current_process`

#### Placeholders expected on slide

The script inserts into placeholders named or labeled:
- `Yield`
- `Tensile`
- `Elongation`
- `summary`

#### Files expected in resolved Mechanical folder

Mapped exactly as:
- `Yield` -> `boxplot_YP_(MPa).png`
- `Tensile` -> `boxplot_TS_(MPa).png`
- `Elongation` -> `boxplot_El_%.png`
- `summary` -> `summary_table.png`

#### Folder resolution behavior

Primary current contract:

```text
<root>/<Grade>_<Current>_<ThicknessRange>/
```

The resolver searches recursively for this flat combo folder first.

Backward-compatible fallback layouts are also still supported:

```text
<root>/<Grade>_root_folder/<Grade>/<Grade>_<Current>/<ThicknessRange>/
<root>/<Grade>/<Grade>_<Current>/<ThicknessRange>/
<root>/<Grade>/<ThicknessRange>/
```

Thickness matching rules:
- direct exact match if the slide cell already contains a range
- otherwise numeric lookup against available range folders
- when multiple ranges contain a value, choose the narrowest range first

#### Insertion behavior

The actual image placement logic is very similar to the CAD inserter:
- prefer picture placeholder insertion when available
- otherwise overlay, center, and remove the original placeholder

## 5. File Contracts Worth Preserving

### Mechanical output contract

This is a shared dependency between tabs.

Mechanical writes to:

```text
<selected mechanical root>/<Grade>_<Current Process Path or Current_process>_<Thickness Range>/
```

Copy Boxplots relies on that naming pattern.

### Reference process convention

Any filename containing `^` is treated as the reference process.

Effects:
- Mechanical normalization uses it as the baseline
- ML dataset carries `is_reference_process`

### API naming contract

Frontend JS expects these public API methods to exist:
- `browse_folder`
- `browse_file`
- `save_file`
- `open_docs`
- `export_templates_bundle`
- `export_nx_scripts_bundle`
- all `run_*` workflow methods in [`api.py`](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/api.py)

## 6. Templates / Help / Bundled Assets

Other important bundled files:
- [`template.pptx`](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/template.pptx)
- [`model_parts_list.xlsx`](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/model_parts_list.xlsx)
- [`parts.csv`](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/parts.csv)
- [`NX_CAD_related/NX_screenshots_Component_level.py`](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/NX_CAD_related/NX_screenshots_Component_level.py)
- [`NX_CAD_related/NX_screenshots_Vehicle_level.py`](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/NX_CAD_related/NX_screenshots_Vehicle_level.py)
- [`USER_GUIDE.html`](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/USER_GUIDE.html)

The Templates & Scripts pane uses `api.py` helper methods to export zip bundles containing these files.

## 7. Fast Debugging Checklist for the Follow-Up Bug

If the next discussion is about screenshot copying into PowerPoint, the first questions should be:

1. Which workflow is broken?
   - Copy CAD
   - Copy Boxplots

2. Is the failure in matching or insertion?
   - image not found
   - placeholder not found
   - wrong placeholder chosen
   - image inserted but wrong target
   - image inserted but cropped/positioned incorrectly
   - placeholder removed incorrectly

3. What is the actual slide/table contract in the failing deck?
   - exact header text
   - exact placeholder names
   - visible placeholder labels
   - whether there are multiple matching tables or placeholders

4. What is the actual filesystem contract in the failing case?
   - flat image folder vs structured row folders for CAD
   - current Mechanical combo folder naming for Boxplots
   - whether filenames contain `ISO`
   - whether single-part rows are expected to go to `LH` or `RH`

5. Which internal stage likely failed?
   - `find_table_and_col_index()` or `find_table_with_headers()`
   - `resolve_structured_row()`
   - `parse_part_cell_text()`
   - `match_iso_variant_for_part()` / `match_image_for_part()`
   - `get_placeholder_by_name()`
   - `insert_image_into_placeholder()`

## 8. Recommended Starting Files for Future Investigation

If the next bug is about CAD screenshots to PPT:
- [`logic/Copy_CAD_to_presentation.py`](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/logic/Copy_CAD_to_presentation.py)
- [`api.py`](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/api.py)
- [`web/js/app.js`](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/web/js/app.js)

If the next bug is about Mechanical visuals to PPT:
- [`logic/copy_boxplots_to_ppt_updated.py`](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/logic/copy_boxplots_to_ppt_updated.py)
- [`logic/mechanical_properties.py`](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/logic/mechanical_properties.py)

If the next bug is about UI state or tab dispatch:
- [`web/index.html`](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/web/index.html)
- [`web/js/app.js`](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/web/js/app.js)
- [`api.py`](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/api.py)
