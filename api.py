"""
api.py — Python bridge class exposed to JavaScript via pywebview.

Every public method is callable from JS as:
    await window.pywebview.api.method_name(arg1, arg2, ...)

Long-running analyses are dispatched to daemon threads; progress and log
events are pushed back to JS via window.evaluate_js().

The logic/ modules are imported here exactly as they were in the tkinter
tabs — zero changes to formulas, calculations, or data pipelines.
"""

import io
import json
import logging
import os
import re
import shutil
import sys
import threading
import zipfile
import csv
from datetime import datetime
from pathlib import Path
from typing import Optional, Union

import pandas as pd
import webview
from openpyxl import load_workbook

# ── Logic imports (unchanged) ──────────────────────────────────────────────
from logic import chemistry_comparison
from logic import excel_to_ppt
from logic import mechanical_properties
from logic import ml_insights
from logic import Copy_CAD_to_presentation as cad_logic
from logic import copy_boxplots_to_ppt_updated as boxplots_logic


PROJECT_ROOT_NAME = "material_comparision"
PROJECT_TEMPLATE_DIR = "01_Template"
PROJECT_CAD_DIR = "02_CAD"
PROJECT_CAD_STRUCTURED_DIR = "NX screenshots structured"
PROJECT_MECHANICAL_DIR = "03_Mechanical"
PROJECT_OUTPUT_DIR = "04_Output"


# ── Stdout capture (forwards print() calls to the UI console) ─────────────
class _StdoutCapture(io.TextIOBase):
    """Context-manager that temporarily redirects sys.stdout/stderr to a callback."""

    def __init__(self, callback):
        self._cb = callback
        self._old_out = None
        self._old_err = None

    def __enter__(self):
        self._old_out = sys.stdout
        self._old_err = sys.stderr
        sys.stdout = self
        sys.stderr = self
        return self

    def __exit__(self, *_):
        sys.stdout = self._old_out
        sys.stderr = self._old_err

    def write(self, s: str):
        s = s.strip()
        if s:
            self._cb(s)

    def flush(self):
        pass


# ── Logging bridge (forwards Python logging → UI console) ─────────────────
class _TkLogHandler(logging.Handler):
    def __init__(self, callback):
        super().__init__()
        self._cb = callback

    def emit(self, record):
        try:
            self._cb(self.format(record))
        except Exception:
            pass


# ══════════════════════════════════════════════════════════════════════════════
class API:
    """Exposed to JS as window.pywebview.api.*"""

    def __init__(self):
        self.window: Optional[webview.Window] = None   # set by app.py after creation

    # ── Internal helpers ───────────────────────────────────────────────────

    def _emit(self, tab: str, event: str, data):
        """Thread-safe push of an event to the JS frontend."""
        payload = json.dumps({"tab": tab, "event": event, "data": data}, default=str)
        try:
            self.window.evaluate_js(f"window.__pyEvent({payload})")
        except Exception:
            pass

    def _log(self, tab: str, msg: str):
        self._emit(tab, "log", str(msg).rstrip())

    def _table(self, tab: str, title: str, columns: list[str], rows: list[list[str]]):
        self._emit(tab, "table", {"title": title, "columns": columns, "rows": rows})

    def _progress(self, tab: str, pct: int, msg: str = ""):
        self._emit(tab, "progress", {"pct": int(pct), "msg": msg})

    @staticmethod
    def _opt(v) -> Optional[float]:
        """Parse an optional numeric string; return None if blank."""
        s = str(v).strip() if v is not None else ""
        return float(s) if s else None

    @staticmethod
    def _resource_path(relative_path: str) -> str:
        """Resolve a bundled resource path for dev runs and PyInstaller builds."""
        try:
            base = sys._MEIPASS  # type: ignore[attr-defined]
        except AttributeError:
            base = os.path.abspath(".")
        return os.path.join(base, relative_path)

    # ── File / Folder dialogs ──────────────────────────────────────────────

    def browse_folder(self):
        result = self.window.create_file_dialog(webview.FileDialog.FOLDER)
        return result[0] if result else None

    def browse_file(self, file_types=None):
        ft = tuple(file_types) if file_types else ()
        result = self.window.create_file_dialog(webview.FileDialog.OPEN, file_types=ft)
        return result[0] if result else None

    def save_file(self, suggested_name: str):
        result = self.window.create_file_dialog(
            webview.FileDialog.SAVE,
            save_filename=suggested_name,
        )
        return result if isinstance(result, str) else (result[0] if result else None)

    def _write_zip_bundle(self, destination: str, files: list[tuple[str, bytes]]):
        dest = Path(destination)
        dest.parent.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(dest, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for arcname, content in files:
                zf.writestr(arcname, content)
        return str(dest)

    @staticmethod
    def _normalize_project_name(project_name: str) -> str:
        cleaned = re.sub(r"[^A-Za-z0-9]+", "_", str(project_name or "").strip())
        cleaned = re.sub(r"_+", "_", cleaned).strip("_").lower()
        if not cleaned:
            raise ValueError("Please enter a project name before creating the project.")
        return cleaned

    @classmethod
    def _project_root_name(cls, project_name: str) -> str:
        return f"{cls._normalize_project_name(project_name)}_{PROJECT_ROOT_NAME}"

    @classmethod
    def _project_root(cls, parent_dir: Union[str, Path], project_name: str) -> Path:
        return Path(parent_dir) / cls._project_root_name(project_name)

    @staticmethod
    def _project_paths(project_root: Union[str, Path]) -> dict[str, Path]:
        root = Path(project_root)
        return {
            "root": root,
            "template_dir": root / PROJECT_TEMPLATE_DIR,
            "template_pptx": root / PROJECT_TEMPLATE_DIR / "template.pptx",
            "model_parts_list": root / PROJECT_TEMPLATE_DIR / "model_parts_list.xlsx",
            "cad_dir": root / PROJECT_CAD_DIR,
            "cad_structured_dir": root / PROJECT_CAD_DIR / PROJECT_CAD_STRUCTURED_DIR,
            "mechanical_dir": root / PROJECT_MECHANICAL_DIR,
            "output_dir": root / PROJECT_OUTPUT_DIR,
        }

    def _validate_project_root(self, project_root: Union[str, Path]) -> dict[str, Path]:
        paths = self._project_paths(project_root)
        root = paths["root"]
        if not root.name.endswith(f"_{PROJECT_ROOT_NAME}"):
            raise ValueError(
                f"Project root must end with '_{PROJECT_ROOT_NAME}'."
            )
        if not root.is_dir():
            raise FileNotFoundError(f"Project root not found: {root}")
        required_dirs = [
            paths["template_dir"],
            paths["cad_dir"],
            paths["cad_structured_dir"],
            paths["mechanical_dir"],
            paths["output_dir"],
        ]
        missing = [str(path) for path in required_dirs if not path.is_dir()]
        if missing:
            raise FileNotFoundError(
                "Project folder is missing required directories: " + ", ".join(missing)
            )
        return paths

    @staticmethod
    def _write_bytes_if_missing(path: Path, content: bytes) -> bool:
        if path.exists():
            return False
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(content)
        return True

    def _read_resource_bytes(self, relative_path: str) -> bytes:
        path = Path(self._resource_path(relative_path))
        if not path.exists():
            raise FileNotFoundError(f"Bundled file not found: {relative_path}")
        return path.read_bytes()

    def _extract_part_numbers_from_workbook(self, workbook_path: str) -> list[str]:
        path = Path(workbook_path)
        if not path.is_file():
            raise FileNotFoundError(f"Parts list workbook not found: {workbook_path}")

        workbook = load_workbook(path, read_only=True, data_only=True)
        try:
            sheet = workbook.active

            header_row_idx = None
            target_col_idx = None
            for row_idx, row in enumerate(sheet.iter_rows(min_row=1, max_row=25, values_only=True), start=1):
                for col_idx, cell_value in enumerate(row, start=1):
                    header = str(cell_value or "").strip()
                    if header.lower() == "part number":
                        header_row_idx = row_idx
                        target_col_idx = col_idx
                        break
                if target_col_idx is not None:
                    break

            if target_col_idx is None:
                raise ValueError("Selected workbook is missing a 'Part Number' column.")

            values = []
            for row in sheet.iter_rows(min_row=header_row_idx + 1, values_only=True):
                if target_col_idx > len(row):
                    continue
                value = str(row[target_col_idx - 1] or "").strip()
                if value:
                    values.append(value)

            if not values:
                raise ValueError("Selected workbook has a 'Part Number' column but no part values.")
            return values
        finally:
            workbook.close()

    def _build_parts_csv_bytes(self, workbook_path: str) -> bytes:
        part_numbers = self._extract_part_numbers_from_workbook(workbook_path)
        out = io.StringIO()
        writer = csv.writer(out, lineterminator="\n")
        writer.writerow(["Part Identifier"])
        for value in part_numbers:
            writer.writerow([value])
        return out.getvalue().encode("utf-8")

    def _customize_vehicle_script(self, raw_text: str, vehicle_part_identifier: str) -> str:
        part = vehicle_part_identifier.strip()
        if not part:
            return raw_text
        replacement = f"ALWAYS_SHOW_IDENTIFIER = {json.dumps(part)}"
        return re.sub(
            r'ALWAYS_SHOW_IDENTIFIER\s*=\s*"[^"]*"',
            replacement,
            raw_text,
            count=1,
        )

    def _render_nx_script_text(
        self,
        script_type: str,
        vehicle_part_identifier: str = "",
        overrides: Optional[dict] = None,
    ) -> tuple[str, bytes]:
        profile_name = "vehicle" if script_type == "vehicle" else "component"
        script_name = (
            "NX_screenshots_Vehicle_level.py"
            if profile_name == "vehicle"
            else "NX_screenshots_Component_level.py"
        )

        unified_text = self._read_resource_bytes(
            "NX_CAD_related/NX_screenshots_unified.py"
        ).decode("utf-8")

        runtime_overrides = dict(overrides or {})
        if profile_name == "vehicle" and vehicle_part_identifier.strip():
            runtime_overrides["always_show_identifier"] = vehicle_part_identifier.strip()

        launcher = (
            "\n\nif __name__ == \"__main__\":\n"
            f"    main(profile_name={profile_name!r}, overrides={runtime_overrides!r})\n"
        )
        return script_name, (unified_text + launcher).encode("utf-8")

    def create_project_folder(self, parent_dir: str, project_name: str):
        parent = Path(str(parent_dir or "").strip())
        if not parent.is_dir():
            raise FileNotFoundError(f"Parent folder not found: {parent_dir}")

        normalized_project_name = self._normalize_project_name(project_name)
        paths = self._project_paths(self._project_root(parent, normalized_project_name))
        created_paths: list[str] = []
        skipped_paths: list[str] = []

        for key in ["root", "template_dir", "cad_dir", "cad_structured_dir", "mechanical_dir", "output_dir"]:
            path = paths[key]
            if path.exists():
                skipped_paths.append(str(path))
            else:
                path.mkdir(parents=True, exist_ok=True)
                created_paths.append(str(path))

        seeded_files = [
            (paths["template_pptx"], self._read_resource_bytes("template.pptx")),
            (paths["model_parts_list"], self._read_resource_bytes("model_parts_list.xlsx")),
        ]
        for target, content in seeded_files:
            if self._write_bytes_if_missing(target, content):
                created_paths.append(str(target))
            else:
                skipped_paths.append(str(target))

        return {
            "status": "success",
            "project_name": normalized_project_name,
            "project_root": str(paths["root"]),
            "created_paths": created_paths,
            "skipped_paths": skipped_paths,
        }

    def export_nx_scripts_bundle(
        self,
        script_type: str = "component",
        vehicle_part_identifier: str = "",
        workbook_path: str = "",
    ):
        workbook_path = str(workbook_path or "").strip()
        if not workbook_path:
            raise ValueError("Please select the parts list workbook used to create the slides.")

        bundle_name = (
            "nx_vehicle_level_bundle.zip" if script_type == "vehicle" else "nx_component_level_bundle.zip"
        )
        save_path = self.save_file(bundle_name)
        if not save_path:
            return {"status": "cancelled"}

        script_name, script_bytes = self._render_nx_script_text(
            script_type,
            vehicle_part_identifier=vehicle_part_identifier,
        )
        parts_csv_bytes = self._build_parts_csv_bytes(workbook_path)

        files = [
            ("parts.csv", parts_csv_bytes),
            (script_name, script_bytes),
        ]
        output = self._write_zip_bundle(save_path, files)
        return {"status": "success", "output": output}

    def write_nx_bundle_into_project(
        self,
        project_root: str,
        script_type: str = "component",
        vehicle_part_identifier: str = "",
        workbook_path: str = "",
    ):
        paths = self._validate_project_root(project_root)
        workbook_path = str(workbook_path or "").strip() or str(paths["model_parts_list"])
        parts_csv_bytes = self._build_parts_csv_bytes(workbook_path)

        overrides = {
            "output_dir": str(paths["cad_structured_dir"]),
            "structured_output_dir": str(paths["cad_structured_dir"]),
            "summary_csv": str(paths["cad_dir"] / "nx_screenshot_summary.csv"),
            "structured_only_export": True,
        }
        script_name, script_bytes = self._render_nx_script_text(
            script_type,
            vehicle_part_identifier=vehicle_part_identifier,
            overrides=overrides,
        )

        written_paths: list[str] = []
        parts_csv_path = paths["cad_dir"] / "parts.csv"
        parts_csv_path.write_bytes(parts_csv_bytes)
        written_paths.append(str(parts_csv_path))

        script_path = paths["cad_dir"] / script_name
        script_path.write_bytes(script_bytes)
        written_paths.append(str(script_path))

        return {"status": "success", "written_paths": written_paths, "project_root": str(paths["root"])}

    @staticmethod
    def _thickness_range_label(thickness_min: float, thickness_max: float) -> str:
        return f"{thickness_min:g}-{thickness_max:g}"

    @staticmethod
    def _validate_folder_segment(label: str, value: str) -> str:
        cleaned = value.strip()
        if not cleaned:
            raise ValueError(f"{label} is required for the centralized Mechanical output folder.")
        if re.search(r'[<>:"/\\|?*]', cleaned):
            raise ValueError(
                f"{label} contains characters that are not valid in folder names."
            )
        return cleaned

    def _mechanical_output_dir(self, p: dict, folder: str) -> Path:
        grade = self._validate_folder_segment("Grade", str(p.get("output_grade", "")))
        current_raw = str(p.get("output_current_process_path", "")).strip() or "Current_process"
        current = self._validate_folder_segment("Current Process Path", current_raw)
        current_dir = current.replace(" ", "-")
        thickness_dir = self._thickness_range_label(
            float(p["thickness_min"]),
            float(p["thickness_max"]),
        )
        project_root = str(p.get("project_root", "") or "").strip()
        if project_root:
            base_root = self._validate_project_root(project_root)["mechanical_dir"]
        else:
            base_root = Path(folder)
        return base_root / f"{grade}_{current_dir}_{thickness_dir}"

    @staticmethod
    def _excel_updated_pptx_path(paths: dict[str, Path]) -> Path:
        workbook = paths["model_parts_list"]
        return workbook.with_name(f"{workbook.stem}_updated.pptx")

    # ── Excel → PPT ────────────────────────────────────────────────────────

    def run_excel_to_ppt(self, excel_path: str, pptx_path: str):
        def _work():
            with _StdoutCapture(lambda s: self._log("excel", s)):
                try:
                    self._progress("excel", 10, "Starting…")
                    self._log("excel", "Starting Excel → PPT process…")
                    result = excel_to_ppt.process_files(excel_path, pptx_path)
                    if result:
                        self._progress("excel", 100, "Done")
                        self._log("excel", "Process completed successfully.")
                        self._emit("excel", "done", {"status": "success"})
                    else:
                        self._progress("excel", 0, "Failed")
                        self._log("excel", "Process failed — column mismatch or no data.")
                        self._emit("excel", "done", {"status": "failed"})
                except Exception as e:
                    self._progress("excel", 0, "Error")
                    self._log("excel", f"[ERROR] {e}")
                    self._emit("excel", "error", str(e))
        threading.Thread(target=_work, daemon=True).start()
        return {"status": "started"}

    def run_excel_to_ppt_project(self, project_root: str):
        paths = self._validate_project_root(project_root)
        excel_path = paths["model_parts_list"]
        pptx_path = paths["template_pptx"]
        if not excel_path.is_file():
            raise FileNotFoundError(f"Missing model parts list: {excel_path}")
        if not pptx_path.is_file():
            raise FileNotFoundError(f"Missing template: {pptx_path}")
        return self.run_excel_to_ppt(str(excel_path), str(pptx_path))

    # ── Mechanical Properties ──────────────────────────────────────────────

    def run_mechanical_boxplots(self, p: dict):
        """
        p keys: folder, thickness_min, thickness_max,
                yp_min, yp_max, ts_min, ts_max, el_min, el_max,
                boxplot_width, boxplot_height, ascending (bool)
        """
        def _work():
            with _StdoutCapture(lambda s: self._log("mechanical", s)):
                try:
                    folder    = p["folder"]
                    t_min     = float(p["thickness_min"])
                    t_max     = float(p["thickness_max"])
                    bw        = float(p.get("boxplot_width",  10))
                    bh        = float(p.get("boxplot_height", 2.5))
                    ascending = bool(p.get("ascending", False))
                    opt       = self._opt
                    output_dir = self._mechanical_output_dir(p, folder)
                    output_dir.mkdir(parents=True, exist_ok=True)

                    ref = {
                        "YP (MPa)": {"min": opt(p.get("yp_min")), "max": opt(p.get("yp_max")),
                                     "xlabel": "Yield Strength (MPa)"},
                        "TS (MPa)": {"min": opt(p.get("ts_min")), "max": opt(p.get("ts_max")),
                                     "xlabel": "Tensile Strength (MPa)"},
                        "El %":     {"min": opt(p.get("el_min")), "max": opt(p.get("el_max")),
                                     "xlabel": "Elongation (%)"},
                    }

                    self._progress("mechanical", 10, "Loading Excel files…")
                    kw = ["Thickness (mm)", "YP (MPa)", "TS (MPa)", "El %"]
                    dataframes = mechanical_properties.process_excel_files(folder, t_min, t_max, kw)

                    if not dataframes:
                        self._emit("mechanical", "error",
                                   "No files had rows within the selected thickness range.")
                        return

                    self._progress("mechanical", 30, "Scoring & ranking…")
                    rank_df, detail_df = mechanical_properties.score_process_paths(
                        dataframes=dataframes, reference_values=ref,
                        term_weights=(0.6, 0.3, 0.1), use_reference_band=True,
                    )
                    rank_df = mechanical_properties.normalize_scores_by_caret(rank_df, dataframes)

                    caret_names = [fn.replace(".xlsx", "") for fn in dataframes if "^" in fn]
                    caret = caret_names[0] if caret_names else None
                    if caret:
                        c_row  = rank_df[rank_df["Process Path"] == caret]
                        others = rank_df[rank_df["Process Path"] != caret].sort_values(
                            "ProcessScore", ascending=ascending
                        )
                        rank_df = pd.concat([c_row, others]).reset_index(drop=True)
                    else:
                        rank_df = rank_df.sort_values(
                            "ProcessScore", ascending=ascending
                        ).reset_index(drop=True)

                    rank_df = mechanical_properties.attach_quality_index(rank_df)

                    self._progress("mechanical", 40, "Saving ranking CSVs…")
                    rank_df.to_csv(output_dir / "process_ranking.csv", index=False)
                    detail_df.to_csv(output_dir / "process_ranking_details.csv", index=False)
                    self._log("mechanical", f"Centralized Mechanical output: {output_dir}")
                    self._log("mechanical", f"Saved {output_dir / 'process_ranking.csv'}")
                    self._log("mechanical", f"Saved {output_dir / 'process_ranking_details.csv'}")

                    order = rank_df["Process Path"].tolist()
                    props = list(ref.keys())
                    base, end = 45, 85

                    self._progress("mechanical", base, "Generating boxplots…")
                    for i, prop in enumerate(props, 1):
                        mechanical_properties.generate_boxplots(
                            dataframes=dataframes,
                            reference_values={prop: ref[prop]},
                            thickness_min=t_min, thickness_max=t_max,
                            output_folder=str(output_dir), boxplot_size=(bw, bh),
                            process_path_order=order,
                        )
                        self._progress("mechanical",
                                       base + int((end - base) * i / len(props)),
                                       f"Boxplot: {prop}")

                    self._progress("mechanical", 92, "Building summary table…")
                    summary_data = [
                        mechanical_properties.compute_summary(df, fn.replace(".xlsx", ""))
                        for fn, df in dataframes.items()
                    ]
                    summary_df = pd.DataFrame(summary_data)
                    summary_df["Process Path"] = pd.Categorical(
                        summary_df["Process Path"], categories=order, ordered=True
                    )
                    summary_df = summary_df.sort_values("Process Path").reset_index(drop=True)
                    mechanical_properties.save_summary_as_image(
                        summary_df, "summary_table.png", output_folder=str(output_dir)
                    )

                    # Print score table to log
                    view_cols = [c for c in
                                 ["Rank", "Process Path", "ProcessScore", "QualityIndex"]
                                 if c in rank_df.columns]
                    disp = rank_df[view_cols].copy()
                    if "ProcessScore" in disp:
                        disp["ProcessScore"] = disp["ProcessScore"].map(lambda x: f"{x:.3f}")
                    if "QualityIndex" in disp:
                        disp["QualityIndex"] = disp["QualityIndex"].map(
                            lambda x: f"{x:.0f}" if pd.notna(x) else ""
                        )
                    self._log("mechanical", "\n=== Process Scores (caret=1.0, QI=100) ===")
                    self._table(
                        "mechanical",
                        "Process Scores (caret=1.0, QI=100)",
                        columns=list(disp.columns),
                        rows=disp.fillna("").astype(str).values.tolist(),
                    )

                    self._progress("mechanical", 100, "Complete!")
                    self._emit(
                        "mechanical",
                        "done",
                        {
                            "status": "success",
                            "folder": str(output_dir),
                            "copy_boxplots_export": str(output_dir),
                            "partial_reason": None,
                        },
                    )

                except Exception as e:
                    self._progress("mechanical", 0, "Error")
                    self._log("mechanical", f"[ERROR] {e}")
                    self._emit("mechanical", "error", str(e))

        threading.Thread(target=_work, daemon=True).start()
        return {"status": "started"}

    def run_mechanical_linegraphs(self, p: dict):
        def _work():
            with _StdoutCapture(lambda s: self._log("mechanical", s)):
                try:
                    folder = p["folder"]
                    t_min  = float(p["thickness_min"])
                    t_max  = float(p["thickness_max"])
                    pw     = float(p.get("boxplot_width",  10))
                    ph     = float(p.get("boxplot_height", 2.5))
                    opt    = self._opt
                    output_dir = self._mechanical_output_dir(p, folder)
                    output_dir.mkdir(parents=True, exist_ok=True)

                    ref = {
                        "YP (MPa)": {"min": opt(p.get("yp_min")), "max": opt(p.get("yp_max")),
                                     "xlabel": "Yield Strength (MPa)"},
                        "TS (MPa)": {"min": opt(p.get("ts_min")), "max": opt(p.get("ts_max")),
                                     "xlabel": "Tensile Strength (MPa)"},
                        "El %":     {"min": opt(p.get("el_min")), "max": opt(p.get("el_max")),
                                     "xlabel": "Elongation (%)"},
                    }

                    self._progress("mechanical", 10, "Loading Excel files…")
                    kw = ["Thickness (mm)", "YP (MPa)", "TS (MPa)", "El %"]
                    dataframes = mechanical_properties.process_excel_files(folder, t_min, t_max, kw)

                    self._progress("mechanical", 60, "Generating line graphs…")
                    mechanical_properties.generate_line_graphs(
                        dataframes=dataframes, reference_values=ref,
                        thickness_min=t_min, thickness_max=t_max,
                        output_folder=str(output_dir), plot_size=(pw, ph),
                    )

                    self._progress("mechanical", 100, "Complete!")
                    self._log("mechanical", f"Centralized Mechanical output: {output_dir}")
                    self._log("mechanical", "Line graphs generated successfully.")
                    self._emit(
                        "mechanical",
                        "done",
                        {"status": "success", "folder": str(output_dir), "partial_reason": None},
                    )

                except Exception as e:
                    self._progress("mechanical", 0, "Error")
                    self._log("mechanical", f"[ERROR] {e}")
                    self._emit("mechanical", "error", str(e))

        threading.Thread(target=_work, daemon=True).start()
        return {"status": "started"}

    def open_docs(self):
        import subprocess
        guide_path = self._resource_path("USER_GUIDE.html")
        if not os.path.exists(guide_path):
            return {"error": f"File not found: {guide_path}"}
        try:
            if sys.platform.startswith("win"):
                os.startfile(guide_path)  # type: ignore[attr-defined]
            elif sys.platform.startswith("darwin"):
                subprocess.Popen(["open", guide_path])
            else:
                subprocess.Popen(["xdg-open", guide_path])
            return {"status": "ok"}
        except Exception as e:
            return {"error": str(e)}

    def open_project_model_parts_list(self, project_root: str):
        import subprocess
        paths = self._validate_project_root(project_root)
        workbook = paths["model_parts_list"]
        if not workbook.is_file():
            return {"error": f"File not found: {workbook}"}
        try:
            if sys.platform.startswith("win"):
                os.startfile(str(workbook))  # type: ignore[attr-defined]
            elif sys.platform.startswith("darwin"):
                subprocess.Popen(["open", str(workbook)])
            else:
                subprocess.Popen(["xdg-open", str(workbook)])
            return {"status": "ok", "path": str(workbook)}
        except Exception as e:
            return {"error": str(e)}

    def open_project_root(self, project_root: str):
        import subprocess
        paths = self._validate_project_root(project_root)
        root = paths["root"]
        try:
            if sys.platform.startswith("win"):
                os.startfile(str(root))  # type: ignore[attr-defined]
            elif sys.platform.startswith("darwin"):
                subprocess.Popen(["open", str(root)])
            else:
                subprocess.Popen(["xdg-open", str(root)])
            return {"status": "ok", "path": str(root)}
        except Exception as e:
            return {"error": str(e)}

    # ── Chemistry Properties ───────────────────────────────────────────────

    def run_chemistry_boxplots(self, p: dict):
        def _work():
            with _StdoutCapture(lambda s: self._log("chemistry", s)):
                try:
                    folder = p["folder"]
                    w = float(p.get("width",  5))
                    h = float(p.get("height", 5))
                    self._progress("chemistry", 30, "Loading files…")
                    dataframes = chemistry_comparison.process_excel_files(folder)
                    self._progress("chemistry", 60, "Generating boxplots…")
                    chemistry_comparison.generate_seaborn_boxplots_for_elements(
                        dataframes, ["c", "si", "mn", "p", "s", "ceq"], folder, (w, h)
                    )
                    self._progress("chemistry", 100, "Complete!")
                    self._log("chemistry", "Chemistry boxplots generated successfully.")
                    self._emit("chemistry", "done", {"status": "success"})
                except Exception as e:
                    self._progress("chemistry", 0, "Error")
                    self._log("chemistry", f"[ERROR] {e}")
                    self._emit("chemistry", "error", str(e))

        threading.Thread(target=_work, daemon=True).start()
        return {"status": "started"}

    def run_chemistry_statlines(self, p: dict):
        def _work():
            with _StdoutCapture(lambda s: self._log("chemistry", s)):
                try:
                    folder = p["folder"]
                    w    = float(p.get("width",  5))
                    h    = float(p.get("height", 5))
                    refs = p.get("refs", {})     # {"c": 0.12, "si": None, …}

                    self._progress("chemistry", 20, "Loading files…")
                    dataframes = chemistry_comparison.process_excel_files(folder)
                    elements = ["c", "si", "mn", "p", "s", "ceq"]

                    for i, elem in enumerate(elements, 1):
                        ref_val = refs.get(elem)
                        if ref_val is not None:
                            try:
                                ref_val = float(ref_val)
                            except (TypeError, ValueError):
                                ref_val = None
                        chemistry_comparison.generate_stat_lines_for_element(
                            dataframes=dataframes, element=elem,
                            ref_value=ref_val,
                            output_folder=folder, plot_size=(w, h),
                        )
                        self._progress("chemistry",
                                       20 + int(70 * i / len(elements)),
                                       f"Stat lines: {elem.upper()}")

                    self._progress("chemistry", 100, "Complete!")
                    self._log("chemistry", "Stat-line plots generated successfully.")
                    self._emit("chemistry", "done", {"status": "success"})

                except Exception as e:
                    self._progress("chemistry", 0, "Error")
                    self._log("chemistry", f"[ERROR] {e}")
                    self._emit("chemistry", "error", str(e))

        threading.Thread(target=_work, daemon=True).start()
        return {"status": "started"}

    def run_chemistry_summary(self, p: dict):
        def _work():
            with _StdoutCapture(lambda s: self._log("chemistry", s)):
                try:
                    folder = p["folder"]
                    self._progress("chemistry", 40, "Loading files…")
                    dataframes = chemistry_comparison.process_excel_files(folder)
                    self._progress("chemistry", 70, "Building summary…")
                    summary_df = chemistry_comparison.create_summary_table(dataframes)
                    formatted  = chemistry_comparison.format_summary_table_uniform_decimals(
                        summary_df
                    )
                    chemistry_comparison.save_summary_as_image(
                        formatted, "chemical_summary_table.png", output_folder=folder
                    )
                    self._progress("chemistry", 100, "Complete!")
                    self._log("chemistry", "Chemical summary table saved as chemical_summary_table.png")
                    self._emit("chemistry", "done", {"status": "success"})
                except Exception as e:
                    self._progress("chemistry", 0, "Error")
                    self._log("chemistry", f"[ERROR] {e}")
                    self._emit("chemistry", "error", str(e))

        threading.Thread(target=_work, daemon=True).start()
        return {"status": "started"}

    # ── Copy CAD to Slides ─────────────────────────────────────────────────

    def _process_copy_cad(self, tab: str, pptx_in: Path, pptx_out: Path, img_dir: Path, log_level: str):
        cad_logic.setup_logging(log_level)
        handler = _TkLogHandler(lambda s: self._log(tab, s))
        handler.setFormatter(logging.Formatter(
            "%(asctime)s %(levelname)-7s %(message)s", datefmt="%H:%M:%S"
        ))
        lg = logging.getLogger("pptx_inserter")
        lg.addHandler(handler)
        lg.propagate = False
        try:
            return cad_logic.process_presentation(
                pptx_in=pptx_in,
                pptx_out=pptx_out,
                img_dir=img_dir,
                target_header="Part Number ",
                default_single_target="LH",
            )
        finally:
            lg.removeHandler(handler)

    def _process_copy_boxplots(self, tab: str, pptx_in: Path, pptx_out: Path, grades_root: Optional[Path], log_level: str):
        boxplots_logic.setup_logging(log_level)
        handler = _TkLogHandler(lambda s: self._log(tab, s))
        handler.setFormatter(logging.Formatter(
            "%(asctime)s %(levelname)-7s %(message)s", datefmt="%H:%M:%S"
        ))
        lg = logging.getLogger("pptx_boxplots")
        lg.addHandler(handler)
        lg.propagate = False
        try:
            return boxplots_logic.process_presentation(
                pptx_in=pptx_in,
                pptx_out=pptx_out,
                materials_root=grades_root,
            )
        finally:
            lg.removeHandler(handler)

    def run_copy_cad(self, p: dict):
        def _work():
            try:
                pptx_in   = Path(p["pptx_in"])
                img_dir   = Path(p["img_dir"])
                log_level = p.get("log_level", "INFO")
                pptx_out  = pptx_in.with_name(f"{pptx_in.stem}_inserted_cad.pptx")

                self._progress("cad", 5, "Processing…")
                rc = self._process_copy_cad("cad", pptx_in, pptx_out, img_dir, log_level)
                pct = 100 if rc == 0 else 90
                status = "success" if rc == 0 else "partial"
                self._progress("cad", pct, "Complete!" if rc == 0 else "Completed with issues")
                self._log("cad", f"Saved: {pptx_out}")
                self._emit("cad", "done", {"status": status, "output": str(pptx_out)})

            except Exception as e:
                self._progress("cad", 0, "Error")
                self._log("cad", f"[ERROR] {e}")
                self._emit("cad", "error", str(e))

        threading.Thread(target=_work, daemon=True).start()
        return {"status": "started"}

    # ── Copy Boxplots to Slides ────────────────────────────────────────────

    def run_copy_boxplots(self, p: dict):
        def _work():
            try:
                pptx_in     = Path(p["pptx_in"])
                grades_str  = p.get("grades_root", "").strip()
                grades_root = Path(grades_str) if grades_str else None
                log_level   = p.get("log_level", "INFO")
                pptx_out    = pptx_in.with_name(f"{pptx_in.stem}_inserted_boxplots.pptx")

                self._progress("boxplots", 5, "Processing…")
                rc = self._process_copy_boxplots("boxplots", pptx_in, pptx_out, grades_root, log_level)
                pct    = 100 if rc == 0 else 90
                status = "success" if rc == 0 else "partial"
                self._progress("boxplots", pct, "Complete!" if rc == 0 else "Completed with issues")
                self._log("boxplots", f"Saved: {pptx_out}")
                self._emit("boxplots", "done", {"status": status, "output": str(pptx_out)})

            except Exception as e:
                self._progress("boxplots", 0, "Error")
                self._log("boxplots", f"[ERROR] {e}")
                self._emit("boxplots", "error", str(e))

        threading.Thread(target=_work, daemon=True).start()
        return {"status": "started"}

    def build_presentation(self, project_root: str, log_level: str = "INFO"):
        def _work():
            try:
                paths = self._validate_project_root(project_root)
                if not paths["template_pptx"].is_file():
                    raise FileNotFoundError(f"Missing template: {paths['template_pptx']}")
                if not any(paths["cad_structured_dir"].iterdir()):
                    raise FileNotFoundError(f"No structured CAD screenshots found under: {paths['cad_structured_dir']}")
                if not any(paths["mechanical_dir"].iterdir()):
                    raise FileNotFoundError(f"No Mechanical outputs found under: {paths['mechanical_dir']}")

                timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                final_ppt = paths["output_dir"] / f"presentation_{timestamp}.pptx"
                cad_ppt = paths["output_dir"] / f"presentation_{timestamp}__cad_tmp.pptx"
                boxplots_ppt = paths["output_dir"] / f"presentation_{timestamp}__boxplots_tmp.pptx"
                excel_updated_ppt = self._excel_updated_pptx_path(paths)
                source_ppt = excel_updated_ppt if excel_updated_ppt.is_file() else paths["template_pptx"]

                self._progress("build", 10, "Copying base presentation…")
                shutil.copy2(source_ppt, final_ppt)
                if source_ppt == excel_updated_ppt:
                    self._log("build", f"Using Excel-generated presentation as base: {source_ppt}")
                else:
                    self._log("build", f"Excel-generated presentation not found; using template as base: {source_ppt}")
                self._log("build", f"Working presentation: {final_ppt}")

                self._progress("build", 35, "Inserting CAD screenshots…")
                cad_rc = self._process_copy_cad("build", final_ppt, cad_ppt, paths["cad_dir"], log_level)
                if cad_ppt.exists():
                    cad_ppt.replace(final_ppt)

                self._progress("build", 70, "Inserting boxplots and summary…")
                boxplots_rc = self._process_copy_boxplots("build", final_ppt, boxplots_ppt, paths["mechanical_dir"], log_level)
                if boxplots_ppt.exists():
                    boxplots_ppt.replace(final_ppt)

                status = "success" if cad_rc == 0 and boxplots_rc == 0 else "partial"
                self._progress("build", 100, "Complete!" if status == "success" else "Completed with issues")
                self._log("build", f"Saved final presentation: {final_ppt}")
                self._emit(
                    "build",
                    "done",
                    {
                        "status": status,
                        "output": str(final_ppt),
                        "cad_status": cad_rc,
                        "boxplots_status": boxplots_rc,
                        "partial_reason": None if status == "success" else "One or more insertion steps reported issues.",
                    },
                )
            except Exception as e:
                self._progress("build", 0, "Error")
                self._log("build", f"[ERROR] {e}")
                self._emit("build", "error", str(e))

        threading.Thread(target=_work, daemon=True).start()
        return {"status": "started"}

    # ── ML Insights ────────────────────────────────────────────────────────

    def run_ml_insights(self, p: dict):
        def _work():
            with _StdoutCapture(lambda s: self._log("ml", s)):
                try:
                    folder = p["folder"]
                    t_min  = float(p["thickness_min"])
                    t_max  = float(p["thickness_max"])
                    opt    = self._opt

                    ref = {
                        "YP (MPa)": {"min": opt(p.get("yp_min")), "max": opt(p.get("yp_max")),
                                     "xlabel": "Yield Strength (MPa)"},
                        "TS (MPa)": {"min": opt(p.get("ts_min")), "max": opt(p.get("ts_max")),
                                     "xlabel": "Tensile Strength (MPa)"},
                        "El %":     {"min": opt(p.get("el_min")), "max": opt(p.get("el_max")),
                                     "xlabel": "Elongation (%)"},
                    }

                    self._progress("ml", 25, "Building ML dataset…")
                    artifacts = ml_insights.run_ml_insights(folder, t_min, t_max, ref)

                    self._progress("ml", 100, "Complete!")
                    self._log("ml", f"Dataset:            {artifacts.dataset_csv}")
                    self._log("ml", f"Predictions:        {artifacts.predictions_csv}")
                    self._log("ml", f"Feature importance: {artifacts.feature_importance_csv}")
                    self._log("ml", f"Metrics:            {artifacts.metrics_json}")
                    self._emit("ml", "done", {"status": "success"})

                except Exception as e:
                    self._progress("ml", 0, "Error")
                    self._log("ml", f"[ERROR] {e}")
                    self._emit("ml", "error", str(e))

        threading.Thread(target=_work, daemon=True).start()
        return {"status": "started"}
