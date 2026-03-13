
# gui/tab_ml_insights.py

import threading
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import ttkbootstrap as ttk

from logic import ml_insights
from gui.theme import FONTS, COLORS


def create_ml_insights_tab(notebook, *_callbacks_unused):
    """
    ML Insights (Coming Soon) tab — redesigned UI, original logic preserved.

    Sections:
      1. Input Folder
      2. Thickness Range
      3. Reference Values  (YP / TS / El spec limits)
      4. Run button
      5. Footer: status label + progress bar + log + watermark
    """
    tab = ttk.Frame(notebook)
    notebook.add(tab, text="ML Insights (Coming Soon)")
    tab.columnconfigure(0, weight=1)

    # ── State variables ────────────────────────────────────────────────────
    folder_var        = tk.StringVar()
    thickness_min_var = tk.StringVar(value="0.6")
    thickness_max_var = tk.StringVar(value="0.8")
    yp_min_var        = tk.StringVar(value="135")
    yp_max_var        = tk.StringVar(value="225")
    ts_min_var        = tk.StringVar(value="270")
    ts_max_var        = tk.StringVar(value="")
    el_min_var        = tk.StringVar(value="41")
    el_max_var        = tk.StringVar(value="50")
    status_var        = tk.StringVar(value="Idle")

    # ── 1. Input Folder ────────────────────────────────────────────────────
    folder_lf = ttk.LabelFrame(
        tab, text="  Input Folder  ", padding=(10, 6), bootstyle="primary"
    )
    folder_lf.grid(row=0, column=0, padx=12, pady=(12, 6), sticky="ew")
    folder_lf.columnconfigure(0, weight=1)

    ttk.Entry(folder_lf, textvariable=folder_var).grid(
        row=0, column=0, padx=(0, 8), pady=4, sticky="ew"
    )
    ttk.Button(
        folder_lf, text="Browse", bootstyle="outline-primary",
        command=lambda: folder_var.set(filedialog.askdirectory()),
    ).grid(row=0, column=1, pady=4)

    # ── 2. Thickness Range ─────────────────────────────────────────────────
    thick_lf = ttk.LabelFrame(
        tab, text="  Thickness Range (mm)  ", padding=(10, 6), bootstyle="secondary"
    )
    thick_lf.grid(row=1, column=0, padx=12, pady=6, sticky="ew")
    for i in range(4):
        thick_lf.columnconfigure(i, weight=1)

    ttk.Label(thick_lf, text="Min:").grid(row=0, column=0, padx=6, pady=4, sticky="w")
    ttk.Entry(thick_lf, textvariable=thickness_min_var).grid(row=0, column=1, padx=6, pady=4, sticky="ew")
    ttk.Label(thick_lf, text="Max:").grid(row=0, column=2, padx=6, pady=4, sticky="w")
    ttk.Entry(thick_lf, textvariable=thickness_max_var).grid(row=0, column=3, padx=6, pady=4, sticky="ew")

    # ── 3. Reference Values / Spec Limits ─────────────────────────────────
    ref_lf = ttk.LabelFrame(
        tab, text="  Reference Values  (Spec Limits)  ", padding=(10, 6), bootstyle="secondary"
    )
    ref_lf.grid(row=2, column=0, padx=12, pady=6, sticky="ew")
    for i in range(4):
        ref_lf.columnconfigure(i, weight=1)

    spec_rows = [
        ("YP Min:", yp_min_var, "YP Max:", yp_max_var),
        ("TS Min:", ts_min_var, "TS Max:", ts_max_var),
        ("El Min:", el_min_var, "El Max:", el_max_var),
    ]
    for i, (l1, v1, l2, v2) in enumerate(spec_rows):
        ttk.Label(ref_lf, text=l1).grid(row=i, column=0, padx=6, pady=3, sticky="w")
        ttk.Entry(ref_lf, textvariable=v1).grid(row=i, column=1, padx=6, pady=3, sticky="ew")
        ttk.Label(ref_lf, text=l2).grid(row=i, column=2, padx=6, pady=3, sticky="w")
        ttk.Entry(ref_lf, textvariable=v2).grid(row=i, column=3, padx=6, pady=3, sticky="ew")

    # ── 4. Run Button ──────────────────────────────────────────────────────
    btn_row = ttk.Frame(tab, padding=(12, 4, 12, 4))
    btn_row.grid(row=3, column=0, sticky="ew")
    btn_row.columnconfigure(0, weight=1)

    run_btn = ttk.Button(btn_row, text="Run ML Insights (Coming Soon)", bootstyle="success")
    run_btn.grid(row=0, column=0, padx=4, pady=2, sticky="ew")

    # ── 5. Footer: status + progress + log + watermark ────────────────────
    footer = ttk.Frame(tab, padding=(12, 4, 12, 8))
    footer.grid(row=4, column=0, sticky="nsew")
    footer.columnconfigure(0, weight=1)
    footer.rowconfigure(2, weight=1)
    tab.rowconfigure(4, weight=1)

    # Status label
    ttk.Label(
        footer, textvariable=status_var,
        font=FONTS["status"], bootstyle="info"
    ).grid(row=0, column=0, sticky="w", pady=(0, 4))

    # Progress bar
    pb_row = ttk.Frame(footer)
    pb_row.grid(row=1, column=0, sticky="ew", pady=(0, 6))
    pb_row.columnconfigure(1, weight=1)

    ttk.Label(pb_row, text="Progress:", foreground="gray").grid(
        row=0, column=0, padx=(0, 8), sticky="w"
    )
    progressbar = ttk.Progressbar(
        pb_row, orient="horizontal", mode="determinate",
        maximum=100, bootstyle="success-striped"
    )
    progressbar.grid(row=0, column=1, sticky="ew")

    # Log window
    log_text = scrolledtext.ScrolledText(
        footer,
        wrap=tk.WORD,
        height=8,
        font=FONTS["log"],
        background=COLORS["log_bg"],
        foreground=COLORS["log_fg"],
        relief="flat",
        borderwidth=0,
        padx=8,
        pady=6,
    )
    log_text.grid(row=2, column=0, sticky="nsew")

    # Watermark
    ttk.Label(
        footer,
        text="Created by Vinay Bhaskarla",
        font=FONTS["watermark"],
        foreground=COLORS["watermark"],
        anchor="center",
    ).grid(row=3, column=0, sticky="ew", pady=(4, 0))

    # ── Local helpers ──────────────────────────────────────────────────────
    def log(msg: str):
        tab.after(0, lambda: (
            log_text.insert(tk.END, msg + ("" if msg.endswith("\n") else "\n")),
            log_text.see(tk.END),
        ))

    def set_progress(val: int):
        tab.after(0, lambda: progressbar.configure(value=val))

    def parse_opt_float(s: str):
        s = s.strip()
        return float(s) if s else None

    # ── Worker (background thread) ──────────────────────────────────────
    def worker():
        try:
            folder = folder_var.get().strip()
            if not folder:
                raise ValueError("Please select an input folder.")

            tmin = float(thickness_min_var.get().strip())
            tmax = float(thickness_max_var.get().strip())

            reference_values = {
                "YP (MPa)": {
                    "min": parse_opt_float(yp_min_var.get()),
                    "max": parse_opt_float(yp_max_var.get()),
                    "xlabel": "Yield Strength (MPa)",
                },
                "TS (MPa)": {
                    "min": parse_opt_float(ts_min_var.get()),
                    "max": parse_opt_float(ts_max_var.get()),
                    "xlabel": "Tensile Strength (MPa)",
                },
                "El %": {
                    "min": parse_opt_float(el_min_var.get()),
                    "max": parse_opt_float(el_max_var.get()),
                    "xlabel": "Elongation (%)",
                },
            }

            tab.after(0, status_var.set, "Building ML dataset...")
            set_progress(25)
            artifacts = ml_insights.run_ml_insights(folder, tmin, tmax, reference_values)
            set_progress(100)
            tab.after(0, status_var.set, "Completed")

            log("ML Insights (Coming Soon) completed.")
            log(f"Dataset:            {artifacts.dataset_csv}")
            log(f"Predictions:        {artifacts.predictions_csv}")
            log(f"Feature importance: {artifacts.feature_importance_csv}")
            log(f"Metrics:            {artifacts.metrics_json}")
            tab.after(0, messagebox.showinfo, "Success", "ML Insights (Coming Soon) completed successfully.")

        except Exception as e:
            set_progress(0)
            tab.after(0, status_var.set, "Error")
            log(f"[ERROR] {e}")
            tab.after(0, messagebox.showerror, "Error", str(e))

    def run():
        threading.Thread(target=worker, daemon=True).start()

    run_btn.configure(command=run)
    return tab
