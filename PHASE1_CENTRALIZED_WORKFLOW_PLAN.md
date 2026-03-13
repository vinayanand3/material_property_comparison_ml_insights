# Phase 1 Plan: Centralized `material_comparision` Workflow With Structured-Only CAD

## Summary
- Add a centralized project root named `material_comparision` while keeping the manual tabs visible.
- Use `02_CAD/NX screenshots structured/` as the only CAD screenshot contract for the centralized workflow.
- Add project-root aware scaffold creation, NX bundle writing, Mechanical output routing, and a new `Build Presentation` tab.

## Key Changes
- `Templates & Scripts`
  - Keep the loose templates zip download.
  - Add `Create Project Folder` to create:
    - `01_Template/`
    - `02_CAD/`
    - `02_CAD/NX screenshots structured/`
    - `03_Mechanical/`
    - `04_Output/`
  - Seed `01_Template/template.pptx` and `01_Template/model_parts_list.xlsx`.
- `Bundle 2 — NX Scripts`
  - Require the project root and the slide workbook.
  - Generate `parts.csv` from the workbook `Part Number` column.
  - Write `parts.csv` and the selected NX script directly into `02_CAD/`.
  - Generate project-mode NX scripts that write only into `02_CAD/NX screenshots structured/`.
- `Mechanical`
  - Add optional project-root mode.
  - When set, write outputs under `03_Mechanical/` while preserving the current Mechanical folder naming contract.
- `Build Presentation`
  - Add a new tab that validates the project root, copies the template into `04_Output/`, inserts CAD first, then inserts boxplots and summary, and saves the timestamped final PPTX.

## Validation
- Scaffold creation must be idempotent and must not overwrite existing template/workbook files.
- Project-mode NX writing must validate the workbook `Part Number` column and the scaffold root.
- Structured-only CAD must work without any dependency on `02_CAD/NX screenshots/`.
- Manual `Copy CAD`, manual `Copy Boxplots`, and loose template download must remain available.
