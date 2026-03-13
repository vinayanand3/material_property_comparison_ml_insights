# -*- coding: utf-8 -*-
"""
Non-GUI runner for mechanical properties analysis with scoring & Quality Index.

What it does:
- Loads & filters Excel data by thickness (via mechanical_properties.py)
- Generates boxplots (no rank labels)
- Computes summary table image
- Scores & ranks process paths with custom weights
- Outputs: process_ranking.csv, process_ranking_details.csv, PNG plots, summary_table.png
"""

import os
import pandas as pd

# Import existing utilities from your mechanical_properties.py
from mechanical_properties import (
    process_excel_files,
    generate_boxplots,
    compute_summary,
    save_summary_as_image,
    score_process_paths,
    attach_quality_index,
)

# =========================================================
# ----------- Configuration (edit as needed) --------------
# =========================================================
# Folder containing your .xlsx files
folder_path = r"C:\Users\X330037\OneDrive - Nissan Motor Corporation\Desktop\Work\1. Office\01. Flexible sourcing overview\4. Publication Draft\grades\SP121B\0.67, 0.71"

# Thickness range
thickness_min = 0.6
thickness_max = 0.8

# Reference values (min/max); TS has one-sided spec (max=None)
reference_values = {
    "YP (MPa)": {"min": 135, "max": 225, "xlabel": "Yield Strength (MPa)"},
    "TS (MPa)": {"min": 270, "max": None, "xlabel": "Tensile Strength (MPa)"},
    "El %":     {"min": 41,  "max": 50,   "xlabel": "Elongation (%)"}
}

# Custom priorities
term_weights = (0.70, 0.20, 0.10)             # InSpec=70%, Center=20%, Stability=10%
property_weights = {"TS (MPa)": 1.0, "YP (MPa)": 2.0, "El %": 1.0}  # YP is 2x

# Column matching keywords for mechanical_properties.process_excel_files(...)
keywords = ["Thickness (mm)", "YP (MPa)", "TS (MPa)", "El %"]

# =========================================================
# ------------------------ Main ---------------------------
# =========================================================
if __name__ == "__main__":
    # Load & filter data
    dataframes = process_excel_files(folder_path, thickness_min, thickness_max, keywords)

    # Score & rank processes with your custom weights
    rank_df, detail_df = score_process_paths(
        dataframes=dataframes,
        reference_values=reference_values,
        property_weights=property_weights,
        term_weights=term_weights,
        use_reference_band=True  # set False to ignore the '^' reference band if present
    )

    # Add Quality Index (0–100) & Grade
    def _grade_from_qi(qi):
        if pd.isna(qi): return None
        if qi >= 90: return "A"
        if qi >= 80: return "B"
        if qi >= 70: return "C"
        if qi >= 60: return "D"
        return "E"

    rank_df = attach_quality_index(rank_df)
    rank_df["Grade"] = rank_df["QualityIndex"].apply(_grade_from_qi)

    # Identify the "current" process path (filename containing '^')
    caret_processes = [fn.replace('.xlsx', '') for fn in dataframes.keys() if '^' in fn]
    current_proc = caret_processes[0] if caret_processes else None

    # Build ranked order (best-first) from the score table
    ranked = rank_df["Process Path"].tolist()

    # If a caret process exists, move it to the very top
    if current_proc in ranked:
        ranked.remove(current_proc)
        process_order = [current_proc] + ranked
    else:
        process_order = ranked  # no caret; keep the ranking order


    # Generate boxplots (NO rank/labels shown)
    generate_boxplots(
        dataframes, reference_values,
        thickness_min, thickness_max,
        output_folder=folder_path,
        process_path_order=process_order
    )

    # Compute and save summary image
    summary_data = [compute_summary(df, filename.replace('.xlsx', '')) for filename, df in dataframes.items()]
    summary_df = pd.DataFrame(summary_data)
    save_summary_as_image(summary_df, output_folder=folder_path)
    # Console output (compact)
    cols_to_show = ["Rank", "Process Path", "QualityIndex", "ProcessScore", "Grade"]
    print("\n=== Process Ranking (with Quality Index) ===")
    print(rank_df[cols_to_show].to_string(index=False))

    # Save CSV outputs
    rank_csv = os.path.join(folder_path, "process_ranking.csv")
    detail_csv = os.path.join(folder_path, "process_ranking_details.csv")
    rank_df.to_csv(rank_csv, index=False)
    detail_df.to_csv(detail_csv, index=False)
    print(f"\nSaved ranking (with QI) to {rank_csv}")
    print(f"Saved ranking details to {detail_csv}")
