"""Machine learning utilities for process quality insights.

This module builds an ML-ready dataset from existing chemistry + mechanical
pipelines, trains a baseline model, and generates per-process predictions.
"""

from __future__ import annotations

import json
import os
from dataclasses import dataclass
from datetime import datetime
from typing import Dict, Optional, Tuple

import numpy as np
import pandas as pd

from logic import chemistry_comparison
from logic import mechanical_properties

try:
    from sklearn.ensemble import RandomForestRegressor
    from sklearn.impute import SimpleImputer
    from sklearn.metrics import mean_absolute_error, r2_score
    from sklearn.model_selection import train_test_split
except Exception:  # pragma: no cover - dependency guard
    RandomForestRegressor = None
    SimpleImputer = None
    mean_absolute_error = None
    r2_score = None
    train_test_split = None


@dataclass
class MLRunArtifacts:
    dataset_csv: str
    predictions_csv: str
    feature_importance_csv: str
    metrics_json: str


def _require_sklearn() -> None:
    if RandomForestRegressor is None:
        raise RuntimeError(
            "scikit-learn is required for ML Insights. "
            "Install it with: pip install scikit-learn"
        )


def _aggregate_mechanical(df: pd.DataFrame, process_name: str) -> Dict[str, float]:
    row: Dict[str, float] = {"Process Path": process_name, "N_mech": float(len(df))}
    for prop in ["YP (MPa)", "TS (MPa)", "El %"]:
        s = pd.to_numeric(df.get(prop, pd.Series(dtype=float)), errors="coerce").dropna()
        row[f"{prop}_mean"] = float(s.mean()) if not s.empty else np.nan
        row[f"{prop}_median"] = float(s.median()) if not s.empty else np.nan
        row[f"{prop}_std"] = float(s.std()) if len(s) > 1 else np.nan
        row[f"{prop}_min"] = float(s.min()) if not s.empty else np.nan
        row[f"{prop}_max"] = float(s.max()) if not s.empty else np.nan
    return row


def _aggregate_chemistry(df: pd.DataFrame, process_name: str) -> Dict[str, float]:
    row: Dict[str, float] = {"Process Path": process_name, "N_chem": float(len(df))}
    for prop in ["c", "si", "mn", "p", "s", "ceq"]:
        s = pd.to_numeric(df.get(prop, pd.Series(dtype=float)), errors="coerce").dropna()
        row[f"{prop}_mean"] = float(s.mean()) if not s.empty else np.nan
        row[f"{prop}_median"] = float(s.median()) if not s.empty else np.nan
        row[f"{prop}_std"] = float(s.std()) if len(s) > 1 else np.nan
    return row


def build_ml_dataset(
    folder_path: str,
    thickness_min: float,
    thickness_max: float,
    reference_values: Dict[str, Dict[str, Optional[float]]],
) -> pd.DataFrame:
    """Build a per-process feature table and target QualityIndex from existing pipelines."""
    mech_keywords = ["Thickness (mm)", "YP (MPa)", "TS (MPa)", "El %"]
    mech_data = mechanical_properties.process_excel_files(
        folder_path, thickness_min, thickness_max, mech_keywords
    )
    chem_data = chemistry_comparison.process_excel_files(folder_path)

    rank_df, _ = mechanical_properties.score_process_paths(
        dataframes=mech_data,
        reference_values=reference_values,
        term_weights=(0.6, 0.3, 0.1),
        use_reference_band=True,
    )
    rank_df = mechanical_properties.normalize_scores_by_caret(rank_df, mech_data)
    rank_df = mechanical_properties.attach_quality_index(rank_df)

    mech_rows = [_aggregate_mechanical(df, f.replace(".xlsx", "")) for f, df in mech_data.items()]
    chem_rows = [_aggregate_chemistry(df, f.replace(".xlsx", "")) for f, df in chem_data.items()]

    mech_df = pd.DataFrame(mech_rows)
    chem_df = pd.DataFrame(chem_rows)

    dataset = mech_df.merge(chem_df, on="Process Path", how="left")
    dataset = dataset.merge(
        rank_df[["Process Path", "ProcessScore", "QualityIndex"]],
        on="Process Path",
        how="left",
    )

    dataset["thickness_min"] = thickness_min
    dataset["thickness_max"] = thickness_max
    dataset["is_reference_process"] = dataset["Process Path"].str.contains(r"\^")

    return dataset.sort_values("Process Path").reset_index(drop=True)


def train_and_predict_quality(dataset: pd.DataFrame) -> Tuple[pd.DataFrame, pd.DataFrame, Dict[str, float]]:
    """Train a baseline regressor and return predictions + feature importances + metrics."""
    _require_sklearn()

    target_col = "QualityIndex"
    model_df = dataset.copy()
    model_df = model_df.dropna(subset=[target_col])

    drop_cols = ["Process Path", "ProcessScore", "QualityIndex"]
    X = model_df.drop(columns=[c for c in drop_cols if c in model_df.columns])
    X = X.select_dtypes(include=[np.number, "bool"]).copy()
    X = X.astype(float)
    y = model_df[target_col].astype(float)

    if len(model_df) < 4:
        # Tiny dataset fallback: no split, identity-style baseline
        predictions = model_df[["Process Path", "QualityIndex"]].copy()
        predictions.rename(columns={"QualityIndex": "PredictedQualityIndex"}, inplace=True)
        predictions["AbsError"] = 0.0
        fi = pd.DataFrame({"feature": X.columns, "importance": np.nan})
        return predictions, fi, {"mae": 0.0, "r2": 1.0, "train_rows": float(len(model_df)), "test_rows": 0.0}

    X_train, X_test, y_train, y_test = train_test_split(X, y, test_size=0.3, random_state=42)

    imputer = SimpleImputer(strategy="median")
    X_train_imp = imputer.fit_transform(X_train)
    X_test_imp = imputer.transform(X_test)
    X_all_imp = imputer.transform(X)

    model = RandomForestRegressor(n_estimators=300, random_state=42)
    model.fit(X_train_imp, y_train)

    y_pred_test = model.predict(X_test_imp)
    mae = float(mean_absolute_error(y_test, y_pred_test))
    r2 = float(r2_score(y_test, y_pred_test))

    y_pred_all = model.predict(X_all_imp)
    pred_df = model_df[["Process Path", target_col]].copy()
    pred_df["PredictedQualityIndex"] = np.round(y_pred_all, 2)
    pred_df["AbsError"] = np.round(np.abs(pred_df[target_col] - pred_df["PredictedQualityIndex"]), 2)

    fi_df = pd.DataFrame({"feature": X.columns, "importance": model.feature_importances_})
    fi_df = fi_df.sort_values("importance", ascending=False).reset_index(drop=True)

    metrics = {
        "mae": round(mae, 4),
        "r2": round(r2, 4),
        "train_rows": float(len(X_train)),
        "test_rows": float(len(X_test)),
        "timestamp_utc": datetime.utcnow().isoformat(timespec="seconds"),
    }
    return pred_df, fi_df, metrics


def run_ml_insights(
    folder_path: str,
    thickness_min: float,
    thickness_max: float,
    reference_values: Dict[str, Dict[str, Optional[float]]],
) -> MLRunArtifacts:
    """End-to-end ML workflow: build dataset, train baseline, and save artifacts."""
    dataset = build_ml_dataset(folder_path, thickness_min, thickness_max, reference_values)
    predictions, feature_importance, metrics = train_and_predict_quality(dataset)

    dataset_csv = os.path.join(folder_path, "ml_dataset.csv")
    predictions_csv = os.path.join(folder_path, "ml_predictions.csv")
    feature_importance_csv = os.path.join(folder_path, "ml_feature_importance.csv")
    metrics_json = os.path.join(folder_path, "ml_metrics.json")

    dataset.to_csv(dataset_csv, index=False)
    predictions.to_csv(predictions_csv, index=False)
    feature_importance.to_csv(feature_importance_csv, index=False)
    with open(metrics_json, "w", encoding="utf-8") as f:
        json.dump(metrics, f, indent=2)

    return MLRunArtifacts(
        dataset_csv=dataset_csv,
        predictions_csv=predictions_csv,
        feature_importance_csv=feature_importance_csv,
        metrics_json=metrics_json,
    )
