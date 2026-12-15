# Materials Engineering Property Comparison Suite

Desktop application for comparing steel manufacturing process routes from Excel data, generating engineering visuals, automating PowerPoint updates, and producing ML-based quality insights.

The current primary UI is a `pywebview` desktop app backed by HTML/CSS/JS. All engineering logic remains in Python under `logic/`.

Try the [read-only MCP server](materials-mcp/README.md) to compare synthetic steel grades and rank fictional suppliers using the existing scoring functions.

## What the application does

Given a folder with one Excel file per process path, the application can:

- score and rank process routes using mechanical properties
- compare chemistry distributions across routes
- compute Carbon Equivalent (Ceq) automatically
- generate boxplots, line/stat plots, and summary tables
- copy Excel tables into PowerPoint slides
- copy CAD screenshots into PowerPoint slides
- copy generated boxplots and summary images into PowerPoint slides
- train a machine-learning model that predicts Quality Index from process-level features

## Current application architecture

### Primary app

- `app.py`: pywebview entry point
- `api.py`: Python-to-JavaScript bridge exposed through `window.pywebview.api`
- `web/`: HTML/CSS/JS frontend
- `logic/`: unchanged calculation and automation modules

### Legacy app

The original Tkinter implementation is still in the repo under `gui/` for reference and fallback use, but the active UI direction is the pywebview frontend.

## Repository structure

```text
property_comparison/
├── app.py
├── api.py
├── README.md
├── USER_GUIDE.html
├── BUILD_WINDOWS.md
├── assets/
│   ├── materials_engineering_icon.ico
│   ├── materials_engineering_icon.png
│   └── materials_engineering_icon.svg
├── web/
│   ├── index.html
│   ├── css/
│   │   └── styles.css
│   └── js/
│       └── app.js
├── logic/
│   ├── mechanical_properties.py
│   ├── chemistry_comparison.py
│   ├── ml_insights.py
│   ├── excel_to_ppt.py
│   ├── Copy_CAD_to_presentation.py
│   ├── copy_boxplots_to_ppt_updated.py
│   ├── copy_images_mechanical_ppt.py
│   ├── run_analysis_no_gui.py
│   └── requirements.txt
└── gui/
    ├── presentation_builder.py
    ├── tab_excel_to_ppt.py
    ├── tab_mechanical.py
    ├── tab_chemistry.py
    ├── tab_copy_cad.py
    ├── tab_copy_boxplots.py
    └── tab_ml_insights.py
```

## Main workflows

### 1. Excel to Slides

Copies data from an Excel file into a matching PowerPoint table layout.

### 2. Mechanical Properties

- filters rows by thickness range
- standardizes mechanical columns using alias matching
- scores each process against YP, TS, and El specification limits
- normalizes to a reference process when a caret file is present
- writes ranking CSVs and engineering plots

### 3. Chemistry Properties

- reads chemistry columns from process Excel files
- compares `c`, `si`, `mn`, `p`, and `s`
- computes `ceq` automatically
- generates chemistry boxplots, stat-line plots, and summary tables

### 4. Copy CAD to Slides

Matches CAD screenshots to slide placeholders and inserts them into a PowerPoint deck.

### 5. Copy Boxplots to Slides

Inserts generated analysis visuals into a PowerPoint presentation.

### 6. ML Insights

Builds a process-level dataset from mechanical and chemistry summaries, then trains a Random Forest regressor to predict Quality Index.

## Data contract

### Mechanical input columns

The mechanical workflow expects these canonical fields, with alias matching supported:

- `Thickness (mm)`
- `YP (MPa)`
- `TS (MPa)`
- `El %`

The pipeline lowercases and strips headers, applies alias matching, converts required columns to numeric, and drops invalid rows for required fields.

### Chemistry input columns

The chemistry workflow expects these lowercase columns:

- `c`
- `si`
- `mn`
- `p`
- `s`

The application then computes Carbon Equivalent using this formula:

```text
Ceq = C + (Si / 30) + (Mn / 20) + 2P + 4S
```

This is intentionally shown as plain text instead of LaTeX so it renders correctly on GitHub.

### Reference process naming

If a filename contains a caret marker, that file is treated as the current-production or reference process.

Current convention used in the app and guide:

```text
^SP121B_Current.xlsx
```

When a reference file is present:

- the reference process is normalized to `Quality Index = 100`
- other process routes are scored relative to that baseline

## Mechanical scoring summary

The backend scoring logic is unchanged from the original Python implementation.

At a high level:

- each mechanical property is scored using in-spec performance and distribution behavior
- process-level scores are combined across `YP`, `TS`, and `El`
- when a reference process exists, scores are normalized against that reference
- `Quality Index` is derived from the normalized process score and presented on a `0-100` style scale, with the reference process fixed at `100`

Core implementation lives in:

- `logic/mechanical_properties.py`

## ML pipeline summary

The ML workflow:

- loads mechanical and chemistry data from the same process files
- aggregates process-level features
- reuses the mechanical workflow to construct the target `QualityIndex`
- trains a `RandomForestRegressor`
- exports prediction, feature-importance, dataset, and metrics artifacts

Core implementation lives in:

- `logic/ml_insights.py`

## Output files

### Mechanical outputs

- `process_ranking.csv`
- `process_ranking_details.csv`
- `summary_table.png`
- `boxplot_*.png`
- mechanical line-graph images

### Chemistry outputs

- `chemical_boxplot_C.png`
- `chemical_boxplot_Si.png`
- `chemical_boxplot_Mn.png`
- `chemical_boxplot_P.png`
- `chemical_boxplot_S.png`
- `chemical_boxplot_Ceq.png`
- `chemical_summary_table.png`
- chemistry stat-line plots

### ML outputs

- `ml_dataset.csv`
- `ml_predictions.csv`
- `ml_feature_importance.csv`
- `ml_metrics.json`

### PowerPoint outputs

- updated `*_updated.pptx` files for the PowerPoint automation workflows

## Running from source

From the `property_comparison/` directory:

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r logic/requirements.txt
python app.py
```

If you want to run the legacy Tkinter version instead:

```bash
python gui/presentation_builder.py
```

## Building a distributable executable

See:

- `BUILD_WINDOWS.md`
- `USER_GUIDE.html`

Current PyInstaller command pattern:

### Windows

```bash
python -m PyInstaller --onefile --noconsole app.py ^
  --icon "assets/materials_engineering_icon.ico" ^
  --add-data "web;web" ^
  --add-data "logic;logic" ^
  --add-data "USER_GUIDE.html;." ^
  --hidden-import "numpy._core._exceptions" ^
  --collect-submodules "numpy" ^
  --collect-submodules "pandas" ^
  --name "MaterialsEngineering"
```

### macOS / Linux

```bash
python -m PyInstaller --onefile --noconsole app.py \
  --icon "assets/materials_engineering_icon.ico" \
  --add-data "web:web" \
  --add-data "logic:logic" \
  --add-data "USER_GUIDE.html:." \
  --hidden-import "numpy._core._exceptions" \
  --collect-submodules "numpy" \
  --collect-submodules "pandas" \
  --name "MaterialsEngineering"
```

## Documentation

Primary end-user documentation:

- `USER_GUIDE.html`

The app sidebar also exposes a dedicated `Help` section that opens the guide directly.

## Important implementation note

The frontend migration to pywebview was done without changing the engineering formulas or backend calculations.

What changed:

- the UI layer moved from Tkinter to HTML/CSS/JS inside pywebview
- the Python logic modules stayed as the source of truth for scoring, chemistry processing, ML, and PowerPoint automation

## Known environment notes

- Windows 10/11 typically includes Edge WebView2 already
- macOS pywebview uses WebKit
- when packaging with PyInstaller, `web/`, `logic/`, and `USER_GUIDE.html` must be bundled
- when packaging on Windows, keep `pyinstaller` and `pyinstaller-hooks-contrib` in sync inside the active virtual environment
- the Windows executable icon is `assets/materials_engineering_icon.ico`

## Recommended starting points

If you are new to the repo:

1. open `USER_GUIDE.html` for the product-level workflow
2. run `python app.py` to inspect the current UI
3. read `api.py` to see how frontend actions map to Python logic
4. inspect `logic/mechanical_properties.py` and `logic/chemistry_comparison.py` for the core engineering pipeline
