
# mechanical_properties.py (top of file)
import matplotlib
matplotlib.use("Agg")  # Use non-GUI backend suitable for background threads & file saving
import os
import sys
from typing import Dict, Tuple, Optional, List
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns
import matplotlib.patches as patches
from PIL import Image, ImageChops



# =============================================================================
# Utilities
# =============================================================================

def resource_path(relative_path: str) -> str:
    """
    Get absolute path to resource, works in dev and PyInstaller bundle.
    """
    try:
        base_path = sys._MEIPASS  # type: ignore[attr-defined]
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)


# =============================================================================
# Data Processing
# =============================================================================

def clean_columns(df: pd.DataFrame) -> pd.DataFrame:
    """
    Normalize column names for matching.
    """
    df = df.copy()
    df.columns = df.columns.str.strip().str.lower()
    return df


def _keyword_aliases() -> Dict[str, List[str]]:
    """Alias map used for deterministic schema matching."""
    return {
        "Thickness (mm)": ["thickness (mm)", "thickness", "gauge", "thk"],
        "YP (MPa)": ["yp (mpa)", "yield strength", "yield", "ys"],
        "TS (MPa)": ["ts (mpa)", "tensile strength", "ultimate tensile", "uts"],
        "El %": ["el %", "elongation", "el", "elong"],
    }


def match_columns(df: pd.DataFrame, keywords: List[str]) -> Dict[str, str]:
    """
    Find first column that contains each keyword (case-insensitive).
    Returns a mapping: {keyword: actual_column_name_in_df}
    """
    matched_cols: Dict[str, str] = {}
    aliases = _keyword_aliases()
    normalized_cols = {str(col).strip().lower(): col for col in df.columns}

    for keyword in keywords:
        # Pass 1: exact alias matching for deterministic selection
        for alias in aliases.get(keyword, [keyword.lower()]):
            if alias in normalized_cols:
                matched_cols[keyword] = normalized_cols[alias]
                break

        # Pass 2: fallback substring matching to preserve compatibility
        if keyword not in matched_cols:
            lower_keyword = keyword.lower()
            for col in df.columns:
                if lower_keyword in str(col).lower():
                    matched_cols[keyword] = col
                    break
    return matched_cols


def process_excel_files(
    folder_path: str,
    thickness_min: float,
    thickness_max: float,
    keywords: List[str]
) -> Dict[str, pd.DataFrame]:
    """
    Read all .xlsx files in folder, match/rename required columns, apply thickness filter,
    and return a dict of DataFrames keyed by filename.
    """
    excel_files = [f for f in os.listdir(folder_path) if f.endswith(".xlsx")]
    if not excel_files:
        raise Exception("No Excel files found in the selected folder.")

    print(f"Detected Excel files: {excel_files}")

    dataframes: Dict[str, pd.DataFrame] = {}
    warnings: List[str] = []

    for file in excel_files:
        df = pd.read_excel(os.path.join(folder_path, file))
        df = clean_columns(df)
        matched_cols = match_columns(df, keywords)

        missing = [k for k in keywords if k not in matched_cols]
        if missing:
            print(f"Skipping {file}: Missing required columns {missing}.")
            continue

        # Keep only matched columns and rename to the canonical keywords
        df_filtered = df[list(matched_cols.values())].copy()
        df_filtered.rename(columns={v: k for k, v in matched_cols.items()}, inplace=True)

        original_rows = len(df_filtered)

        # Coerce all required columns to numeric and drop invalid rows
        for col in keywords:
            df_filtered[col] = pd.to_numeric(df_filtered[col], errors="coerce")
        df_filtered = df_filtered.dropna(subset=keywords).copy()

        # Apply thickness filter
        df_filtered = df_filtered[
            (df_filtered["Thickness (mm)"] >= thickness_min) &
            (df_filtered["Thickness (mm)"] < thickness_max)
        ].copy()

        filtered_rows = len(df_filtered)
        print(f"{file} → Rows before filter: {original_rows}, after filter: {filtered_rows}")

        if filtered_rows == 0:
            warning_msg = (
                f"WARNING: '{file}' has 0 rows within the thickness range "
                f"{thickness_min}–{thickness_max} mm.\n"
                f"(Originally had {original_rows} rows before filtering.)"
            )
            print(warning_msg)
            warnings.append(warning_msg)
            continue

        dataframes[file] = df_filtered

    if not dataframes:
        raise Exception("No valid data found after filtering thickness range.")

    if warnings:
        print("\nSummary of files with no data in the specified thickness range:")
        for w in warnings:
            print(w)

    return dataframes


# =============================================================================
# Summary Table
# =============================================================================

def compute_summary(df: pd.DataFrame, process_name: str) -> Dict[str, Optional[float]]:
    """
    Compute min/median/max/mean for YP (MPa), TS (MPa), El % (with rounding),
    returning a summary dict for a single process path.
    """
    def round_or_none(series_value: Optional[float], ndigits: int) -> Optional[float]:
        return round(series_value, ndigits) if pd.notnull(series_value) else None

    out: Dict[str, Optional[float]] = {
        "Process Path": process_name,
        "N (count)": len(df),
    }

    # YP & TS with integer rounding
    for col, nd in [("YP (MPa)", 0), ("TS (MPa)", 0)]:
        if col in df.columns:
            s = df[col].dropna()
            out[f"{col} Min"] = round_or_none(s.min(), nd)
            out[f"{col} Median"] = round_or_none(s.median(), nd)
            out[f"{col} Max"] = round_or_none(s.max(), nd)
            out[f"{col} Mean"] = round_or_none(s.mean(), nd)
        else:
            out[f"{col} Min"] = out[f"{col} Median"] = out[f"{col} Max"] = out[f"{col} Mean"] = None

    # El % with 1-decimal rounding
    col = "El %"
    if col in df.columns:
        s = df[col].dropna()
        out[f"{col} Min"] = round_or_none(s.min(), 1)
        out[f"{col} Median"] = round_or_none(s.median(), 1)
        out[f"{col} Max"] = round_or_none(s.max(), 1)
        out[f"{col} Mean"] = round_or_none(s.mean(), 1)
    else:
        out[f"{col} Min"] = out[f"{col} Median"] = out[f"{col} Max"] = out[f"{col} Mean"] = None

    return out


def save_summary_as_image(
    df: pd.DataFrame,
    filename: str = "summary_table.png",
    output_folder: Optional[str] = None,
    first_col_width: float = 0.20,
    other_cols_width: float = 0.15,
    base_line_height: float = 0.03
) -> None:
    """
    Render the summary DataFrame as a PNG with wrapped headers/cells.
    Then crop excess whitespace via Pillow.
    """
    filepath = os.path.join(output_folder, filename) if output_folder else filename

    # Wrap headers
    wrapped_headers = ["\n".join(str(col).split()) for col in df.columns]

    # Copy/wrap cells
    wrapped_df = df.copy()

    def custom_wrap_first_column(text: str) -> str:
        words = str(text).split()
        if len(words) > 3:
            return " ".join(words[:3]) + "\n" + "\n".join(words[3:])
        return " ".join(words)

    first_col = df.columns[0]
    wrapped_df[first_col] = wrapped_df[first_col].apply(custom_wrap_first_column)

    for col in wrapped_df.columns[1:]:
        wrapped_df[col] = wrapped_df[col].apply(lambda x: "\n".join(str(x).split()))

    # Build figure
    fig, ax = plt.subplots(figsize=(10, 8))
    ax.axis("tight")
    ax.axis("off")

    col_widths = [first_col_width] + [other_cols_width] * (len(df.columns) - 1)
    table = ax.table(
        cellText=wrapped_df.values,
        colLabels=wrapped_headers,
        cellLoc="center",
        loc="center",
        colWidths=col_widths
    )
    table.auto_set_font_size(False)
    table.set_fontsize(10)
    table.auto_set_column_width(range(len(df.columns)))

    # Dynamic row heights
    nrows = df.shape[0] + 1  # include header
    ncols = df.shape[1]
    for r in range(nrows):
        max_lines = 0
        for c in range(ncols):
            cell = table.get_celld()[(r, c)]
            cell_text = cell.get_text().get_text()
            num_lines = cell_text.count('\n') + 1
            max_lines = max(max_lines, num_lines)
        new_height = base_line_height * max_lines
        for c in range(ncols):
            table.get_celld()[(r, c)].set_height(new_height)

    # Header styling
    for (row, col), cell in table.get_celld().items():
        if row == 0:
            cell.set_text_props(weight='bold', color='black')
            cell.set_facecolor('#d9d9d9')

    plt.savefig(filepath, bbox_inches="tight", pad_inches=0, dpi=300)
    plt.close()
    # print(f"Summary table saved as {filepath}")

    # Crop extraneous margins
    try:
        image = Image.open(filepath).convert("RGB")
        gray = image.convert("L")
        inverted = ImageChops.invert(gray)
        bbox = inverted.getbbox()
        if bbox:
            cropped = image.crop(bbox)
            cropped.save(filepath)
            # print(f"Cropped image saved as {filepath}")
        else:
            print("⚠️ No content found for cropping.")
    except Exception as e:
        print(f"❌ Error during cropping: {e}")


# =============================================================================
# Scoring & Ranking
# =============================================================================

def _safe_bounds(L: Optional[float], U: Optional[float]) -> Tuple[float, float]:
    """
    Return numeric bounds handling None; (-inf, +inf) when missing.
    """
    L_eff = -np.inf if L is None else float(L)
    U_eff = np.inf if U is None else float(U)
    return L_eff, U_eff


def _ref_band_for_property(
    dataframes: Dict[str, pd.DataFrame],
    prop: str
) -> Tuple[Optional[float], Optional[float]]:
    """
    Find reference band [ref_min, ref_max] from any filename containing '^'.
    """
    for filename, df in dataframes.items():
        if '^' in filename and prop in df.columns and not df[prop].dropna().empty:
            return float(df[prop].min()), float(df[prop].max())
    return None, None


def _property_metrics(values: np.ndarray, L: Optional[float], U: Optional[float]) -> Dict[str, float]:
    """
    Compute in-spec fraction, centering score, stability score and summary stats.
    """
    s = pd.Series(values).dropna()
    n = len(s)
    if n == 0:
        return dict(in_spec=np.nan, center_score=np.nan, stability_score=np.nan, p50=np.nan, iqr=np.nan)

    L_eff, U_eff = _safe_bounds(L, U)
    in_spec_mask = (s >= L_eff) & (s <= U_eff)
    in_spec = in_spec_mask.mean()  # fraction

    p25, p50, p75 = s.quantile([0.25, 0.5, 0.75])
    iqr = p75 - p25

    center_score = np.nan
    stability_score = np.nan
    # Centering/stability only if both bounds are finite and ordered
    if np.isfinite(L_eff) and np.isfinite(U_eff) and U_eff > L_eff:
        T = (L_eff + U_eff) / 2.0
        half_width = (U_eff - L_eff) / 2.0
        if half_width > 0:
            center_dev = min(abs(p50 - T) / half_width, 1.0)
            center_score = 1.0 - center_dev
            stability = min(iqr / (U_eff - L_eff), 1.0)
            stability_score = 1.0 - stability

    return dict(in_spec=float(in_spec), center_score=float(center_score), stability_score=float(stability_score),
                p50=float(p50), iqr=float(iqr))


def score_process_paths(
    dataframes: Dict[str, pd.DataFrame],
    reference_values: Dict[str, Dict[str, Optional[float]]],
    property_weights: Optional[Dict[str, float]] = None,
    term_weights: Tuple[float, float, float] = (0.6, 0.3, 0.1),  # (InSpec, Center, Stability)
    use_reference_band: bool = True
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """
    Build a ranked score per process using YP, TS, El%.
    Returns: (rank_df, detail_df) with columns:
      - rank_df: ["Process Path", "ProcessScore", "Rank"]
      - detail_df: ["Process Path", "Property", "N", "InSpecRate", "Median", "IQR", "PropertyScore"]
    """
    props = [p for p in ["YP (MPa)", "TS (MPa)", "El %"] if p in reference_values]
    if property_weights is None:
        property_weights = {p: 1.0 for p in props}

    # Pre-fetch '^' reference bands once
    ref_bands = {p: _ref_band_for_property(dataframes, p) for p in props}

    rows_detail: List[Dict[str, float]] = []
    process_scores: List[Dict[str, float]] = []

    for filename, df in dataframes.items():
        process = filename.replace(".xlsx", "")
        per_prop_scores: List[float] = []
        per_prop_weights: List[float] = []

        for p in props:
            if p not in df.columns:
                continue

            vals = df[p].dropna().values
            L = reference_values[p].get("min", None)
            U = reference_values[p].get("max", None)

            metrics = _property_metrics(vals, L, U)
            w_in, w_ctr, w_stab = term_weights

            # Compose property score from available terms, renormalize weights if missing terms
            terms = []
            weights = []
            if not np.isnan(metrics["in_spec"]):
                terms.append(metrics["in_spec"]); weights.append(w_in)
            if not np.isnan(metrics["center_score"]):
                terms.append(metrics["center_score"]); weights.append(w_ctr)
            if not np.isnan(metrics["stability_score"]):
                terms.append(metrics["stability_score"]); weights.append(w_stab)

            if len(terms) > 0:
                weights = np.array(weights, dtype=float)
                weights = weights / weights.sum()
                Sp = float(np.dot(terms, weights))
            else:
                Sp = np.nan

            # Optional: multiply by fraction inside '^' reference band
            ref_min, ref_max = ref_bands.get(p, (None, None))
            if use_reference_band and ref_min is not None and ref_max is not None and len(vals) > 0:
                frac_in_ref = np.mean((vals >= ref_min) & (vals <= ref_max))
                Sp = Sp * float(frac_in_ref)

            rows_detail.append({
                "Process Path": process,
                "Property": p,
                "N": len(vals),
                "InSpecRate": metrics["in_spec"],
                "Median": metrics["p50"],
                "IQR": metrics["iqr"],
                "PropertyScore": Sp
            })

            if not np.isnan(Sp):
                per_prop_scores.append(Sp)
                per_prop_weights.append(property_weights.get(p, 1.0))

        # Process score: weighted average across available properties
        if len(per_prop_scores) > 0:
            w = np.array(per_prop_weights, dtype=float)
            w = w / w.sum()
            process_score = float(np.dot(per_prop_scores, w))
        else:
            process_score = np.nan

        process_scores.append({"Process Path": process, "ProcessScore": process_score})

    detail_df = pd.DataFrame(rows_detail)
    rank_df = pd.DataFrame(process_scores)
    rank_df["Rank"] = rank_df["ProcessScore"].rank(ascending=False, method="min")
    rank_df = rank_df.sort_values(["ProcessScore"], ascending=False).reset_index(drop=True)

    return rank_df, detail_df



def normalize_scores_by_caret(rank_df: pd.DataFrame, dataframes: Dict[str, pd.DataFrame]) -> pd.DataFrame:
    """
    Scale ProcessScore so that the caret (^) process is exactly 1.0 (QI=100),
    and all other processes are relative to it (score/caret_score). Ranks are
    recomputed for non-caret processes; caret is rank 1 if present.
    """
    out = rank_df.copy()

    # Identify caret processes from filenames in the original data dict
    caret_processes = [fn.replace('.xlsx', '') for fn in dataframes.keys() if '^' in fn]
    caret_proc = caret_processes[0] if caret_processes else None

    if caret_proc is None:
        # No caret; just keep ranks based on absolute scores
        out["Rank"] = out["ProcessScore"].rank(ascending=False, method="min")
        out = out.sort_values(["ProcessScore"], ascending=False).reset_index(drop=True)
        return out

    # Get the caret score
    if caret_proc not in out["Process Path"].values:
        # Defensive fallback: caret not in rank_df (shouldn't happen)
        out["Rank"] = out["ProcessScore"].rank(ascending=False, method="min")
        out = out.sort_values(["ProcessScore"], ascending=False).reset_index(drop=True)
        return out

    caret_score = float(out.loc[out["Process Path"] == caret_proc, "ProcessScore"].iloc[0])

    # Avoid division by zero / NaN
    if not np.isfinite(caret_score) or caret_score == 0:
        # If caret score is invalid, force caret to 1.0 and leave others as-is (clipped to 1.0)
        out["ProcessScore"] = np.minimum(out["ProcessScore"], 1.0)
        out.loc[out["Process Path"] == caret_proc, "ProcessScore"] = 1.0
    else:
        # Normalize by caret
        out["ProcessScore"] = out["ProcessScore"] / caret_score
        out["ProcessScore"] = out["ProcessScore"].clip(0.0, 1.0)  # clamp to [0,1]
        out.loc[out["Process Path"] == caret_proc, "ProcessScore"] = 1.0  # exact top

    # Recompute ranks for non-caret only; caret pinned at 1
    non_caret = out["Process Path"] != caret_proc
    out.loc[~non_caret, "Rank"] = 1

    # Rank others by their normalized score (descending), starting at 2
    others = out.loc[non_caret].sort_values("ProcessScore", ascending=False)
    # Create a rank sequence 2..N
    rank_seq = pd.Series(range(2, 2 + len(others)), index=others.index)
    out.loc[others.index, "Rank"] = rank_seq

    # Final sort: caret first, then others by normalized score
    out = pd.concat([
        out.loc[out["Process Path"] == caret_proc],
        out.loc[non_caret].sort_values("ProcessScore", ascending=False)
    ], axis=0).reset_index(drop=True)

    return out



def attach_quality_index(rank_df: pd.DataFrame) -> pd.DataFrame:
    """
    Add QualityIndex (0–100) to the ranking DataFrame.
    Assumes 'ProcessScore' has already been normalized if needed.
    """
    out = rank_df.copy()
    out["QualityIndex"] = (out["ProcessScore"] * 100).round(1)
    return out



# =============================================================================
# Static Plots (Matplotlib / Seaborn)
# =============================================================================


def generate_boxplots(
    dataframes: Dict[str, pd.DataFrame],
    reference_values: Dict[str, Dict[str, Optional[float]]],
    thickness_min: float,
    thickness_max: float,
    output_folder: Optional[str] = None,
    boxplot_size: Tuple[float, float] = (10, 2.5),
    process_path_order: Optional[List[str]] = None
) -> None:
    """
    Generate per-property boxplots across process paths.
    Orders by process_path_order if provided.
    Draws a transparent reference rectangle for '^' file band if present.
    NO rank numbers on the y-axis labels.
    """
    for prop, limits in reference_values.items():
        agg_data = []
        outliers_data = []

        for filename, df in dataframes.items():
            if prop in df.columns:
                values = df[prop].dropna().tolist()
                process_label = filename.replace('.xlsx', '')
                for val in values:
                    agg_data.append({'Process': process_label, 'Value': val})

                # Outliers by 1.5 IQR rule (per process)
                values_series = df[prop].dropna()
                if len(values_series) >= 1:
                    Q1 = values_series.quantile(0.25)
                    Q3 = values_series.quantile(0.75)
                    IQR = Q3 - Q1
                    lower_bound = Q1 - 1.5 * IQR
                    upper_bound = Q3 + 1.5 * IQR
                    outliers = values_series[(values_series < lower_bound) | (values_series > upper_bound)]
                    for outlier in outliers:
                        outliers_data.append({'Process': process_label, 'Value': outlier})

        if not agg_data:
            continue

        agg_df = pd.DataFrame(agg_data)
        outliers_df = pd.DataFrame(outliers_data)

        # Order processes
        if process_path_order is not None:
            agg_df['Process'] = pd.Categorical(agg_df['Process'], categories=process_path_order, ordered=True)
            agg_df = agg_df.sort_values('Process')
            if not outliers_df.empty:
                outliers_df['Process'] = pd.Categorical(outliers_df['Process'], categories=process_path_order, ordered=True)
                outliers_df = outliers_df.sort_values('Process')
        else:
            agg_df = agg_df.sort_values(by='Process', ascending=False)

        # Always use process names for y-axis (no rank labels)
        y_field = 'Process'

        plt.figure(figsize=boxplot_size)
        ax = sns.boxplot(
            x='Value', y=y_field, data=agg_df,
            showfliers=False, color='lightblue', orient='h', linewidth=1.5
        )
        if not outliers_df.empty:
            sns.stripplot(
                x='Value', y=y_field, data=outliers_df,
                color='black', alpha=0.5, jitter=True, size=4, marker='D'
            )

        # Transparent reference rectangle from '^' file (if present)
        ref_min, ref_max = None, None
        for filename, df in dataframes.items():
            if '^' in filename and prop in df.columns and not df[prop].dropna().empty:
                ref_min = df[prop].min()
                ref_max = df[prop].max()
                break

        if ref_min is not None and ref_max is not None:
            y_lower, y_upper = ax.get_ylim()
            rect = patches.Rectangle(
                (ref_min, y_lower),
                ref_max - ref_min,
                y_upper - y_lower,
                linewidth=0,
                facecolor='green',
                alpha=0.10,
                zorder=0
            )
            ax.add_patch(rect)

        ymin, ymax = ax.get_ylim()
        if limits.get("min") is not None:
            plt.axvline(x=limits["min"], color="r", linestyle="dashed", label=f"Min {limits['min']}")
            plt.text(limits["min"], ymax - 0.05, f"{limits['min']} (MIN)",
                     color="r", fontsize=10, fontweight="bold", ha="center", va="bottom")

        if limits.get("max") is not None:
            plt.axvline(x=limits["max"], color="r", linestyle="dashed", label=f"Max {limits['max']}")
            plt.text(limits["max"], ymax - 0.05, f"{limits['max']} (MAX)",
                     color="r", fontsize=10, fontweight="bold", ha="center", va="bottom")

        plt.xlabel(limits.get('xlabel', prop), fontweight='bold', fontsize=14)
        plt.ylabel('Process Path', fontweight='bold', fontsize=14)
        plt.tick_params(axis='x', labelsize=12)
        plt.tick_params(axis='y', labelsize=12)
        plt.title(
            f"Comparison of {limits.get('xlabel', prop)} ({thickness_min} ≤ Thickness < {thickness_max} mm)",
            pad=30, fontweight='bold', fontsize=16
        )
        plt.tight_layout()
        plt.grid(True)

        filename_out = f"boxplot_{prop.replace(' ', '_')}.png"
        if output_folder:
            filename_out = os.path.join(output_folder, filename_out)

        plt.savefig(filename_out, bbox_inches="tight", dpi=300)
        # print(f"Saved boxplot as {filename_out}")
        plt.close()


def generate_line_graphs(
    dataframes: Dict[str, pd.DataFrame],
    reference_values: Dict[str, Dict[str, Optional[float]]],
    thickness_min: float,
    thickness_max: float,
    output_folder: Optional[str] = None,
    plot_size: Tuple[float, float] = (10, 2.5)
) -> None:
    """
    Generate min/mean/max "range + diamond" line plots per property across processes.
    """
    summary_rows: List[Dict[str, Optional[float]]] = []
    for filename, df in dataframes.items():
        process_label = filename.replace('.xlsx', '')
        row = {"Process Path": process_label}
        for prop in reference_values.keys():
            if prop in df.columns:
                row[f"{prop} Min"] = df[prop].min()
                row[f"{prop} Max"] = df[prop].max()
                row[f"{prop} Mean"] = df[prop].mean()
            else:
                row[f"{prop} Min"] = row[f"{prop} Max"] = row[f"{prop} Mean"] = None
        summary_rows.append(row)

    summary_df = pd.DataFrame(summary_rows).sort_values('Process Path', ascending=False).reset_index(drop=True)

    y_positions = np.arange(len(summary_df))
    process_labels = summary_df['Process Path'].tolist()

    for prop, limits in reference_values.items():
        min_col = f"{prop} Min"
        max_col = f"{prop} Max"
        mean_col = f"{prop} Mean"
        if not all(col in summary_df.columns for col in [min_col, max_col, mean_col]):
            continue

        plt.figure(figsize=plot_size)
        for idx, row in summary_df.iterrows():
            y = y_positions[idx]
            x_min = row[min_col]
            x_max = row[max_col]
            x_mean = row[mean_col]
            if pd.notnull(x_min) and pd.notnull(x_max):
                plt.plot([x_min, x_max], [y, y], color='cornflowerblue', linewidth=2)
                plt.plot(x_min, y, marker="<", color='cornflowerblue', markersize=10)
                plt.plot(x_max, y, marker=">", color='cornflowerblue', markersize=10)
            if pd.notnull(x_mean):
                plt.plot(x_mean, y, marker='D', color='orange', markersize=7)

        plt.ylim(-1, len(summary_df))
        plt.yticks(ticks=y_positions, labels=process_labels, fontsize=12)
        plt.xticks(fontsize=12)
        plt.ylabel('Process Path', fontweight='bold', fontsize=14)
        plt.xlabel(limits.get('xlabel', prop), fontweight='bold', fontsize=14)
        plt.title(
            f"{limits.get('xlabel', prop)} (Min, Mean, Max)\n({thickness_min} ≤ Thickness < {thickness_max} mm)",
            fontweight='bold', fontsize=16, pad=20
        )
        plt.grid(True)
        plt.tight_layout()

        filename_out = f"linegraph_{prop.replace(' ', '_')}_minmeanmax.png"
        if output_folder:
            filename_out = os.path.join(output_folder, filename_out)

        plt.savefig(filename_out, bbox_inches="tight", dpi=300)
        plt.close()
        print(f"Saved enhanced line graph as {filename_out}")


# =========================================================
# Main
# =========================================================

if __name__ == "__main__":
    # Example CLI usage
    folder_path = r"YOUR_FOLDER"
    thickness_min, thickness_max = 0.6, 0.8
    reference_values = {
        "YP (MPa)": {"min": 135, "max": 225, "xlabel": "Yield Strength (MPa)"},
        "TS (MPa)": {"min": 270, "max": None, "xlabel": "Tensile Strength (MPa)"},
        "El %": {"min": 41, "max": 50, "xlabel": "Elongation (%)"}
    }
    keywords = ["Thickness (mm)", "YP (MPa)", "TS (MPa)", "El %"]

    dataframes = process_excel_files(folder_path, thickness_min, thickness_max, keywords)
    rank_df, detail_df = score_process_paths(dataframes, reference_values)
    rank_df = attach_quality_index(rank_df)

    print("\n=== Ranking with Quality Index ===")
    print(rank_df[["Rank", "Process Path", "ProcessScore", "QualityIndex"]])
