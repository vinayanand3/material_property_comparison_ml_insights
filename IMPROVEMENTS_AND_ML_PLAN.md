# Repository Improvement & Machine Learning Plan

## Current state at a glance
- The project is a Tkinter desktop app with multiple tabs (`presentation_builder.py`) wired to analysis and PowerPoint/export utilities in `logic/`.  
- Mechanical and chemistry analysis are implemented as procedural pipelines that read Excel files, compute summary/statistics, and generate charts.  
- There is no top-level README, no test suite, and no packaging/config standard (e.g., `pyproject.toml`).

## High-impact improvements (priority order)

### 1) Add project documentation and onboarding
**Why:** New contributors currently have no quick-start instructions, architecture map, or sample workflow.

**Actions:**
- Add `README.md` with:
  - What each tab does
  - Setup/install steps
  - Example folder input/output
  - How to run GUI and non-GUI scripts
- Add a short `docs/architecture.md` that maps `gui/` to `logic/` modules.
- Add a simple troubleshooting section for common Excel schema mismatches.

### 2) Remove duplicated scoring logic and centralize business rules
**Why:** Scoring logic appears both in `logic/mechanical_properties.py` and `logic/run_analysis_no_gui.py`, which increases drift risk.

**Actions:**
- Keep one canonical scoring implementation in `logic/mechanical_properties.py`.
- Update `run_analysis_no_gui.py` to import and call that shared function only.
- Add unit tests for edge cases:
  - One-sided limits (`max=None`)
  - No valid rows after filtering
  - Missing properties

### 3) Improve logging and stdout handling in GUI
**Why:** Mechanical tab overrides `sys.stdout` and `sys.stderr` globally, which can produce side effects across tabs and threads.

**Actions:**
- Introduce a lightweight logger object per tab (or Python `logging` with a GUI handler).
- Avoid global reassignment of `sys.stdout`; route worker messages through a queue and `after()` polling.
- Standardize log levels (`INFO/WARN/ERROR`) and timestamps.

### 4) Add input validation and schema contracts
**Why:** Column matching is permissive substring matching; this is convenient but can be ambiguous.

**Actions:**
- Define explicit schema profiles for mechanical and chemistry datasets.
- Validate required columns up front and show actionable error messages.
- Add alias maps (e.g., `yield_strength`, `yp`) and deterministic priority rules.

### 5) Package and environment hygiene
**Why:** Dependencies are in `logic/requirements.txt` only; there is no lockfile and no dev tools configuration.

**Actions:**
- Move to `pyproject.toml` (or keep requirements + add `requirements-dev.txt`).
- Add dev tooling: `ruff`/`black`, `pytest`, and pre-commit hooks.
- Pin critical version ranges for reproducibility.

### 6) Performance and scalability
**Why:** Excel reads and plotting are done serially. This is fine at small scale but slow for many files.

**Actions:**
- Add optional parallel file ingestion (thread/process pool) for IO-heavy workloads.
- Cache parsed DataFrames if rerunning with different plotting options.
- Defer expensive plotting until after validation/scoring to fail fast.

### 7) UX improvements for production users
**Why:** Current UI has many numeric inputs without defaults explanation.

**Actions:**
- Add tooltips/help text for each parameter.
- Save/load user presets (last-used folder, thickness range, reference values).
- Add progress stages with estimated remaining steps.

---

## Practical ML roadmap for this project

### Where ML fits naturally
You already compute quality and ranking metrics. ML can extend this in three high-value areas:

1. **Quality prediction (supervised regression/classification)**  
   Predict quality outcomes (or pass/fail probability) from chemistry + process + thickness + mechanical features.

2. **Anomaly detection (unsupervised)**  
   Flag unusual process paths or lot-level batches that deviate from historical behavior.

3. **Recommendation/ranking assistance**  
   Learn which process paths perform best for a target spec envelope and suggest top candidates.

### Step-by-step implementation plan

#### Phase 1: Build an ML-ready dataset
- Create a unified dataset builder script (e.g., `logic/ml_dataset.py`) that merges:
  - chemistry features (`c, si, mn, p, s, ceq`)
  - mechanical summary features (`median, iqr, in-spec rate`)
  - metadata (`process path`, `thickness range`, timestamp/source file)
- Persist as Parquet/CSV with a data dictionary.
- Ensure each row represents a clear entity (coil/batch/process snapshot).

#### Phase 2: Define targets
Choose one initial target:
- **Regression:** predicted `ProcessScore` or `QualityIndex`
- **Classification:** grade class (`A/B/C/D/E`) or pass/fail against spec

Tip: Start with classification if stakeholders think in pass/fail decisions.

#### Phase 3: Train baseline models
Start simple and interpretable:
- Logistic Regression / Random Forest (classification)
- Linear Regression / Random Forest Regressor (regression)

Use:
- train/validation/test split by time or lot grouping (avoid leakage)
- metrics:
  - classification: F1, ROC-AUC, precision/recall
  - regression: MAE, RMSE, R²

#### Phase 4: Explainability and trust
- Add SHAP or feature-importance reports to explain drivers of predictions.
- Store model card metadata:
  - training period
  - feature list
  - metrics by subgroup/process

#### Phase 5: Integrate into GUI
- Add a new tab: **ML Insights**
  - input: folder + target mode
  - output:
    - predicted quality score per process
    - risk flags / anomaly scores
    - top feature drivers
- Export predictions to CSV and optional PowerPoint slide.

### Suggested initial feature set
- Chemistry: `c, si, mn, p, s, ceq`
- Mechanical: `YP/TS/El` min/median/max/mean/IQR/in-spec-rate
- Process context: process path ID, thickness min/max, sample count
- Optional engineered features: ratios (e.g., `TS/YP`), distance-to-spec-center, outlier count

### MLOps-lite (good enough for this repo stage)
- Save model artifacts with version tags in `models/`.
- Use a reproducible training entrypoint (`python -m logic.train_model`).
- Log metrics to a simple JSON/CSV registry.
- Add periodic retraining checklist (monthly/quarterly based on new lots).

### Risks to control early
- **Data leakage:** Avoid using post-outcome features in training.
- **Class imbalance:** If failures are rare, use class weighting or resampling.
- **Domain drift:** New suppliers/grades can shift distributions; monitor drift.
- **Interpretability:** Prefer interpretable baseline models before deep models.

---

## Proposed 2-week execution plan

### Week 1
- Add README + architecture docs
- Refactor duplicate scoring code
- Add `pytest` with 8–12 core tests for parsing/scoring edge cases
- Add robust schema validation and clear GUI errors

### Week 2
- Build ML dataset script
- Train baseline classifier/regressor
- Produce offline evaluation report
- Add a minimal ML Insights tab for batch predictions

