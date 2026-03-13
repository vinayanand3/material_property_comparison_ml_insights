# Centralized Workflow Context

Date: 2026-03-13

This file captures the current state of the app after the centralized `material_comparision` workflow refactor work done in this thread. It is intended to seed a fresh thread without losing the implementation context.

## Overall direction

The app is being simplified around one canonical project root:

- `material_comparision/`

That root is meant to hold:

- `01_Template/`
- `02_CAD/`
- `02_CAD/NX screenshots structured/`
- `03_Mechanical/`
- `04_Output/`

The goal is to reduce file-picking friction and make the app project-driven instead of path-driven.

## Current product direction

The intended UX is now:

1. User starts in `Create Project`
2. User creates the project scaffold
3. The app remembers that project root in background UI state
4. Excel-to-slides, NX screenshot script writing, Mechanical outputs, and final presentation assembly all reuse that root automatically

We are intentionally moving away from repeated browse dialogs.

## What has already been implemented

### 1. Project scaffold backend

Implemented in [api.py](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/api.py):

- project constants:
  - `PROJECT_ROOT_NAME = "material_comparision"`
  - `PROJECT_TEMPLATE_DIR = "01_Template"`
  - `PROJECT_CAD_DIR = "02_CAD"`
  - `PROJECT_CAD_STRUCTURED_DIR = "NX screenshots structured"`
  - `PROJECT_MECHANICAL_DIR = "03_Mechanical"`
  - `PROJECT_OUTPUT_DIR = "04_Output"`

- helper methods:
  - `_project_root(...)`
  - `_project_paths(...)`
  - `_validate_project_root(...)`
  - `_write_bytes_if_missing(...)`

- public API:
  - `create_project_folder(parent_dir: str)`

Behavior:

- asks the user for a parent folder via frontend
- creates `<parent>/material_comparision`
- seeds:
  - `01_Template/template.pptx`
  - `01_Template/model_parts_list.xlsx`
- creates:
  - `02_CAD/`
  - `02_CAD/NX screenshots structured/`
  - `03_Mechanical/`
  - `04_Output/`

The old loose-template export path was removed from the active UI and the old `export_templates_bundle()` backend method has also been removed.

### 2. NX project writing

Implemented in [api.py](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/api.py):

- workbook parsing:
  - `_extract_part_numbers_from_workbook(...)`
  - `_build_parts_csv_bytes(...)`

- public API:
  - `write_nx_bundle_into_project(project_root, script_type, vehicle_part_identifier, workbook_path)`

Current behavior:

- validates the selected project root
- reads `Part Number` from the workbook
- generates `parts.csv`
- writes files directly into `02_CAD/`

Important later simplification:

- `write_nx_bundle_into_project(...)` now defaults the workbook path to:
  - `01_Template/model_parts_list.xlsx`

So the frontend no longer needs to show a workbook picker for this flow.

### 3. NX unified script engine

Implemented in:

- [NX_screenshots_unified.py](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/NX_CAD_related/NX_screenshots_unified.py)

What it does now:

- supports profile-based generation for:
  - `component`
  - `vehicle`
- supports runtime overrides injected by the app
- can run in:
  - legacy mode
  - project structured-only mode

Important project-mode overrides currently used:

- `output_dir`
- `structured_output_dir`
- `summary_csv`
- `structured_only_export = True`

Project-mode target behavior:

- NX scripts generated for the centralized workflow are intended to write only into:
  - `02_CAD/NX screenshots structured/`

Current implementation detail:

- `STRUCTURED_ONLY_EXPORT` was added
- active paths are now runtime-controlled via:
  - `ACTIVE_OUTPUT_DIR`
  - `ACTIVE_STRUCTURED_OUTPUT_DIR`
  - `ACTIVE_SUMMARY_CSV`

Flat `NX screenshots/` is retired from the new centralized contract, but manual/legacy paths in the broader app have not been fully removed yet.

Additional fix made after initial rollout:

- generated NX launcher blocks now embed Python literals instead of JSON literals
- this fixed the NX runtime error:
  - `NameError: name 'true' is not defined`
- implementation detail:
  - script generation in [api.py](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/api.py) now renders:
    - `main(profile_name=..., overrides=...)`
  - using Python-safe `repr(...)` output rather than `json.dumps(...)`

### 4. CAD structured lookup adjustment

Implemented in:

- [logic/Copy_CAD_to_presentation.py](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/logic/Copy_CAD_to_presentation.py)

Change made:

- `_structured_roots(img_dir)` now checks:
  - `img_dir`
  - `img_dir / "NX screenshots structured"`
  - `img_dir.parent / "NX screenshots structured"`

Reason:

- the centralized workflow passes `02_CAD/` as the CAD root
- the structured folder is now expected directly under that root
- this prevents the project workflow from depending on a flat screenshot folder

### 5. Build Presentation backend

Implemented in [api.py](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/api.py):

- helper orchestration:
  - `_process_copy_cad(...)`
  - `_process_copy_boxplots(...)`

- public API:
  - `build_presentation(project_root: str, log_level: str = "INFO")`

Current behavior:

1. validate project root
2. validate:
   - `01_Template/template.pptx`
   - `02_CAD/NX screenshots structured/`
   - `03_Mechanical/`
3. choose the build base presentation:
   - prefer `01_Template/model_parts_list_updated.pptx` if it exists
   - otherwise fall back to `01_Template/template.pptx`
4. copy that base PPT into `04_Output/` with timestamped filename
5. run CAD insertion first
6. run boxplots insertion second
7. save final PPT in `04_Output/`

Note:

- UI label has been renamed from `Build Presentation` to:
  - `Copy Boxplots and CAD`

Backend API name is still `build_presentation(...)`.

Reason for the later fix:

- `Excel to Slides` writes the populated presentation to:
  - `01_Template/model_parts_list_updated.pptx`
- before this fix, the build step always started from the blank template and therefore produced output with no populated Excel-driven slide content

### 6. Mechanical centralized routing

Implemented in [api.py](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/api.py):

- `_mechanical_output_dir(...)` now checks `project_root` in the payload
- if present, it writes under:
  - `<project_root>/03_Mechanical/<Grade>_<Current>_<ThicknessRange>`

UI simplification:

- the visible Mechanical `Project Mode` card was removed
- `mech-project-root` still exists as a hidden field in the page
- frontend background state populates that hidden field when the project is created

So Mechanical is now intended to reuse the same root implicitly, like Excel and NX.

### 7. Excel-to-Slides centralized mode

Implemented in [api.py](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/api.py):

- public API:
  - `run_excel_to_ppt_project(project_root: str)`
  - `open_project_model_parts_list(project_root: str)`

Behavior:

- Excel source is always:
  - `01_Template/model_parts_list.xlsx`
- template PPT is always:
  - `01_Template/template.pptx`

The old visible file-picker UX in the Excel tab has been removed.

### 8. Frontend state model

Main files:

- [web/index.html](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/web/index.html)
- [web/js/app.js](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/web/js/app.js)
- [web/css/styles.css](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/web/css/styles.css)

Current frontend rule:

- when `Create Project` succeeds, `setProjectRootAcrossUi(projectRoot)` is called

That background state currently populates hidden/shared fields for:

- `excel-project-root`
- `nx-project-root`
- `build-project-root`
- `mech-project-root`

This is how the project root is being reused without asking the user repeatedly.

Additional frontend state behavior now implemented:

- the active project root is also shown persistently in the top header
- the header includes:
  - `Open`
  - `Reset`
- the active project root is persisted in browser local storage so it survives reloads
- backend helper added:
  - `open_project_root(project_root: str)`

## Current UI changes already made

### Sidebar order

The left sidebar has been reordered to:

1. `Create Project`
2. `Analysis`
3. `PowerPoint Tools`
4. `Intelligence`
5. `Help`

In `PowerPoint Tools`, the combined tab label is now:

- `Copy Boxplots and CAD`

The visible `PowerPoint Tools` section now contains only:

1. `Copy Boxplots and CAD`

The default app landing tab is now:

- `Create Project`

### Create Project

Current visible UX:

- title:
  - `Create Project`
- copy reduced to:
  - `Select the location to save the project files.`
- button:
  - `Create Project`

Additional visual aid now shown in the pane:

- a scaffold preview under the button showing the folder structure that will be created
- explanatory copy:
  - `Clicking on the above button creates a material_comparision folder with the following structure:`

### NX Screenshots

This flow was moved out of `Create Project` and into its own Analysis tab.

Current visible UX:

- sidebar tab:
  - `NX Screenshots`
- pane title:
  - `NX Screenshots`
- card title:
  - `NX Screenshots Scripts`
- simplified yes/no confirmation flow:
  - `No, Open Parts List To Update`
  - `Yes, Continue`
- no visible project-root browse
- no visible workbook browse
- project root is reused from background state set by `Create Project`

Button styling adjustment in this pane:

- the `No, Open Parts List To Update` action now appears first
- that `No` action is styled as a solid blue button

### Excel to Slides

Current visible UX:

- asks:
  - `Have you updated 01_Template/model_parts_list.xlsx with the required parts and material information?`
- buttons:
  - `No, Open Parts List To Update`
  - `Yes, Generate Slides`

Behavior:

- `Yes, Generate Slides` directly launches the conversion
- `No, Open Parts List To Update` opens the workbook

The old extra `Generate Slides` button was removed.

Button styling adjustment:

- the `No, Open Parts List To Update` action now appears first
- that `No` action is styled as a solid blue button

### Mechanical

Current visible UX:

- visible card title:
  - `Select the mass production data for specific grade.`
- note under browse:
  - `The app will create boxplots under the appropriate <Grade>_<Current Process Path or Current_process>_<Thickness Range> folders.`

The old visible `Project Mode` card was removed.

### Chemistry

Current visible UX:

- card order is now:
  1. `Input Folder`
  2. `Reference Values`
  3. `Plot Size`

This was changed so reference inputs appear before the plot-size controls.

### Copy Boxplots and CAD

Current visible UX:

- the visible `Project Root` card was removed
- the visible `Resolved Paths` card was removed
- the visible `Options` card was removed
- the tab now shows:
  - one `Build Presentation` action
  - explanatory copy stating it uses:
    - CAD screenshots in `02_CAD/NX screenshots structured/`
    - boxplots in `03_Mechanical/`
- progress/status and console remain visible below the action area

Implementation detail:

- `build-project-root` still exists as a hidden field because JS/backend orchestration still depends on that shared project-root state

### Removed visible PowerPoint tabs

The following visible tabs were removed from the sidebar and page:

- `Copy Boxplots`
- `Copy CAD`

Reason:

- the simplified centralized workflow now uses only the combined final-build path
- the backend code paths still exist, but the standalone visible UI entry points were removed

Implementation files:

- [web/index.html](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/web/index.html)
- [web/js/app.js](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/web/js/app.js)

### Header project-root display refinement

The persistent header project-root display was refined further after the initial rollout.

Current behavior:

- it remains visible after project creation and reload
- it stays embedded within the header rather than reading like a floating card
- the filesystem path is shown inside a smaller inner pill for readability
- the full path is available as a hover tooltip
- `Open` and `Reset` remain visible as compact header actions

### User guide rewrite

The user guide was substantially updated to match the simplified centralized workflow.

Main file:

- [USER_GUIDE.html](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/USER_GUIDE.html)

Current guide coverage includes:

- colorful banner and feature-card presentation aligned with the earlier user guide style
- centralized workflow explanation
- launch instructions
- required input data
- folder structure and example input layout
- baseline / reference file conventions
- interactive tab-style explanation of current app sections
- `Understanding Results`
- `Dev Setup`
- `Build Executable`

Important rendering fix:

- inline `code` styling was adjusted so it no longer makes `<pre>` blocks unreadable
- this was needed for folder trees, shell commands, and PyInstaller examples

## Important design decisions made in this thread

1. The project root name is fixed:
   - `material_comparision`

2. The centralized workflow is the main path

3. The app should reuse one shared project root in background state
   - no repeated root selection unless truly needed

   This now includes:
   - persistent header visibility
   - open/reset controls
   - local storage persistence

4. NX screenshot script writing should be its own analysis step
   - separate from project creation
   - still project-root-driven

5. Excel and NX should both guard against stale `model_parts_list.xlsx`
   - user must explicitly confirm they updated it
   - `No` opens the workbook for editing

6. Structured CAD is the source of truth for the centralized flow
   - `02_CAD/NX screenshots structured/`

## Things still in progress / likely follow-up work

These are the most likely next-thread tasks:

### A. Full centralized Mechanical UX alignment

Backend already supports project-root routing.
Frontend still asks for the mass production data folder explicitly, which may still be correct depending on user workflow.

Need to decide whether:

- Mechanical should remain partially manual for selecting source Excel folder
- or whether the source Excel location should also be standardized under the project root

### B. End-to-end validation / regression checks

Major path has now been verified in a real user flow:

- create project
- update `model_parts_list.xlsx`
- run Excel-to-Slides
- write NX script into project
- generate real structured CAD screenshots in `02_CAD/NX screenshots structured/`
- run Mechanical into `03_Mechanical/`
- run `Copy Boxplots and CAD`

This now works after the two follow-up fixes above:

- NX launcher Python literal fix
- build base PPT preference for `model_parts_list_updated.pptx`

Still worth doing later:

- regression testing on another machine
- verify user-guide rendering visually after all style/content changes
- confirm no hidden dependency on the removed standalone PowerPoint tabs

### C. Potential cleanup

Still likely removable later if the centralized workflow fully replaces legacy behavior:

- legacy/manual assumptions in CAD handling
- unused comments/copy left from earlier iterations
- possibly old code paths that are no longer reachable from UI

One example still present:

- `build_presentation(project_root, log_level)` still accepts `log_level`
- the simplified UI no longer exposes a visible build log-level selector

### D. Documentation maintenance

The user guide changed rapidly during this thread.

Future edits should preserve:

- the colorful old-guide-inspired visual style
- the centralized project-root workflow
- the detailed `Dev Setup` and `Build Executable` instructions
- the `Understanding Results` section
- the current tab names:
  - `Create Project`
  - `NX Screenshots`

## Current file areas touched in this thread

Primary files:

- [api.py](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/api.py)
- [web/index.html](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/web/index.html)
- [web/js/app.js](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/web/js/app.js)
- [web/css/styles.css](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/web/css/styles.css)
- [USER_GUIDE.html](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/USER_GUIDE.html)
- [NX_CAD_related/NX_screenshots_unified.py](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/NX_CAD_related/NX_screenshots_unified.py)
- [logic/Copy_CAD_to_presentation.py](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/logic/Copy_CAD_to_presentation.py)

Also added during this thread:

- [PHASE1_CENTRALIZED_WORKFLOW_PLAN.md](/Users/vinay/Documents/35_codex/Material_Properties_comparison_ML/PHASE1_CENTRALIZED_WORKFLOW_PLAN.md)

## Recommended starting point for the next thread

If opening a new thread, start from:

1. Read this file
2. Inspect current git status
3. Confirm current branch and recent commits, especially:
   - `07b9535 Remove standalone PowerPoint tool tabs`
   - `dbe68b1 Use Excel-generated presentation during build`
   - `45a5a2c Fix generated NX script Python literals`
   - `a26f570 Update user guide for simplified workflow`
4. Continue with:
   - any remaining UI cleanup only if new issues are found
   - cross-machine regression testing
   - final merge preparation once behavior is stable
