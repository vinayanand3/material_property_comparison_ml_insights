
# gui/tab_mechanical.py

import os
import sys
import threading
import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import ttkbootstrap as ttk

from logic import mechanical_properties
from gui.theme import FONTS, COLORS


class StdoutRedirector:
    """Redirect print/log output to a provided callback (e.g., log window)."""
    def __init__(self, log_callback):
        self.log_callback = log_callback

    def write(self, s):
        if s:
            self.log_callback(s)

    def flush(self):
        pass


def create_mechanical_tab(notebook, *_callbacks_unused):
    """
    Mechanical Properties tab — redesigned UI, original logic preserved.

    Sections:
      1. Input Folder
      2. Thickness Range
      3. Specification Limits
      4. Plot Size + Sort Order  (side by side)
      5. Action buttons
      6. Footer: progress bar + log + watermark
    """
    tab = ttk.Frame(notebook)
    notebook.add(tab, text="Mechanical Properties")
    tab.columnconfigure(0, weight=1)

    # ── State variables ────────────────────────────────────────────────────
    folder_var         = tk.StringVar()
    thickness_min_var  = tk.StringVar()
    thickness_max_var  = tk.StringVar()
    yp_min_var         = tk.StringVar()
    yp_max_var         = tk.StringVar()
    ts_min_var         = tk.StringVar()
    ts_max_var         = tk.StringVar()
    el_min_var         = tk.StringVar()
    el_max_var         = tk.StringVar()
    boxplot_width_var  = tk.StringVar(value="10")
    boxplot_height_var = tk.StringVar(value="2.5")
    status_var         = tk.StringVar()
    sort_order_var     = tk.StringVar(value="Descending")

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
        command=lambda: folder_var.set(filedialog.askdirectory())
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

    # ── 3. Specification Limits ────────────────────────────────────────────
    spec_lf = ttk.LabelFrame(
        tab, text="  Specification Limits  ", padding=(10, 6), bootstyle="secondary"
    )
    spec_lf.grid(row=2, column=0, padx=12, pady=6, sticky="ew")
    for i in range(4):
        spec_lf.columnconfigure(i, weight=1)

    spec_rows = [
        ("Yield Strength (MPa)",  yp_min_var, yp_max_var),
        ("Tensile Strength (MPa)", ts_min_var, ts_max_var),
        ("Elongation (%)",         el_min_var, el_max_var),
    ]
    for i, (prop, v_min, v_max) in enumerate(spec_rows):
        ttk.Label(spec_lf, text=f"{prop}  Min:").grid(row=i, column=0, padx=6, pady=3, sticky="w")
        ttk.Entry(spec_lf, textvariable=v_min).grid(row=i, column=1, padx=6, pady=3, sticky="ew")
        ttk.Label(spec_lf, text="Max:").grid(row=i, column=2, padx=6, pady=3, sticky="w")
        ttk.Entry(spec_lf, textvariable=v_max).grid(row=i, column=3, padx=6, pady=3, sticky="ew")

    # ── 4. Plot Size + Sort Order (side by side) ───────────────────────────
    options_row = ttk.Frame(tab)
    options_row.grid(row=3, column=0, padx=12, pady=6, sticky="ew")
    options_row.columnconfigure(0, weight=3)
    options_row.columnconfigure(1, weight=1)

    plot_lf = ttk.LabelFrame(
        options_row, text="  Plot Size  (W x H)  ", padding=(10, 6), bootstyle="secondary"
    )
    plot_lf.grid(row=0, column=0, padx=(0, 6), sticky="ew")
    for i in range(4):
        plot_lf.columnconfigure(i, weight=1)

    ttk.Label(plot_lf, text="Width:").grid(row=0, column=0, padx=6, pady=4, sticky="w")
    ttk.Entry(plot_lf, textvariable=boxplot_width_var).grid(row=0, column=1, padx=6, pady=4, sticky="ew")
    ttk.Label(plot_lf, text="Height:").grid(row=0, column=2, padx=6, pady=4, sticky="w")
    ttk.Entry(plot_lf, textvariable=boxplot_height_var).grid(row=0, column=3, padx=6, pady=4, sticky="ew")

    sort_lf = ttk.LabelFrame(
        options_row, text="  Sort Order  ", padding=(10, 6), bootstyle="secondary"
    )
    sort_lf.grid(row=0, column=1, sticky="ew")
    sort_lf.columnconfigure(0, weight=1)
    ttk.Combobox(
        sort_lf, textvariable=sort_order_var,
        values=["Ascending", "Descending"], state="readonly"
    ).grid(row=0, column=0, padx=4, pady=4, sticky="ew")

    # ── 5. Action Buttons ──────────────────────────────────────────────────
    btn_row = ttk.Frame(tab, padding=(12, 4, 12, 4))
    btn_row.grid(row=4, column=0, sticky="ew")
    btn_row.columnconfigure((0, 1, 2), weight=1)

    btn_run  = ttk.Button(btn_row, text="Generate Box Plots",    bootstyle="success")
    btn_line = ttk.Button(btn_row, text="Generate Line Graphs",  bootstyle="outline-success")
    btn_help = ttk.Button(btn_row, text="Help / Docs",           bootstyle="outline-secondary")

    btn_run .grid(row=0, column=0, padx=4, pady=2, sticky="ew")
    btn_line.grid(row=0, column=1, padx=4, pady=2, sticky="ew")
    btn_help.grid(row=0, column=2, padx=4, pady=2, sticky="ew")

    # ── 6. Footer: progress bar + log window + watermark ──────────────────
    footer = ttk.Frame(tab, padding=(12, 4, 12, 8))
    footer.grid(row=5, column=0, sticky="nsew")
    footer.columnconfigure(0, weight=1)
    footer.rowconfigure(1, weight=1)
    tab.rowconfigure(5, weight=1)

    # Progress row
    pb_row = ttk.Frame(footer)
    pb_row.grid(row=0, column=0, sticky="ew", pady=(0, 6))
    pb_row.columnconfigure(1, weight=1)

    ttk.Label(pb_row, text="Progress:", foreground="gray").grid(
        row=0, column=0, padx=(0, 8), sticky="w"
    )
    progressbar = ttk.Progressbar(
        pb_row, orient="horizontal", mode="determinate",
        maximum=100, bootstyle="success-striped"
    )
    progressbar.grid(row=0, column=1, sticky="ew")

    # Log window (styled ScrolledText — not a ttkbootstrap widget)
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
    log_text.grid(row=1, column=0, sticky="nsew")

    # Watermark
    ttk.Label(
        footer,
        text="Created by Vinay Bhaskarla",
        font=FONTS["watermark"],
        foreground=COLORS["watermark"],
        anchor="center",
    ).grid(row=2, column=0, sticky="ew", pady=(4, 0))

    # ── Local helpers ──────────────────────────────────────────────────────
    def log(message: str):
        log_text.insert(tk.END, message + ("" if message.endswith("\n") else "\n"))
        log_text.see(tk.END)

    def set_progress(value: int):
        progressbar["value"] = value

    # Redirect stdout/stderr so print() calls in worker threads appear in the log
    sys.stdout = StdoutRedirector(log)
    sys.stderr = StdoutRedirector(log)

    def ui_set_status(msg: str):
        tab.after(0, status_var.set, msg)

    def ui_set_progress(val: int):
        tab.after(0, set_progress, val)

    def parse_entry(var: tk.StringVar):
        val = var.get().strip()
        return float(val) if val else None

    # ── Worker (runs off the main thread) ──────────────────────────────────
    def run_analysis_worker(
        folder, thickness_min, thickness_max,
        boxplot_width, boxplot_height,
        yp_min, yp_max, ts_min, ts_max, el_min, el_max,
        ascending
    ):
        try:
            ui_set_status("Processing Excel files...")
            ui_set_progress(10)

            reference_values = {
                "YP (MPa)": {"min": yp_min, "max": yp_max, "xlabel": "Yield Strength (MPa)"},
                "TS (MPa)": {"min": ts_min, "max": ts_max, "xlabel": "Tensile Strength (MPa)"},
                "El %":     {"min": el_min, "max": el_max, "xlabel": "Elongation (%)"},
            }

            keywords = ["Thickness (mm)", "YP (MPa)", "TS (MPa)", "El %"]
            dataframes = mechanical_properties.process_excel_files(
                folder, thickness_min, thickness_max, keywords
            )

            if not dataframes:
                tab.after(0, messagebox.showinfo, "No Data",
                          "No files had rows within the selected thickness range.")
                return

            # Score & rank
            ui_set_status("Scoring & ranking processes...")
            ui_set_progress(30)
            rank_df, detail_df = mechanical_properties.score_process_paths(
                dataframes=dataframes,
                reference_values=reference_values,
                term_weights=(0.6, 0.3, 0.1),
                use_reference_band=True,
            )

            # Normalize by caret (^)
            rank_df = mechanical_properties.normalize_scores_by_caret(rank_df, dataframes)

            # Apply sort, keeping caret process at the top
            caret_proc_names = [fn.replace(".xlsx", "") for fn in dataframes.keys() if "^" in fn]
            caret_proc = caret_proc_names[0] if caret_proc_names else None
            if caret_proc:
                caret_row = rank_df[rank_df["Process Path"] == caret_proc]
                others_df = rank_df[rank_df["Process Path"] != caret_proc].sort_values(
                    "ProcessScore", ascending=ascending
                )
                rank_df = pd.concat([caret_row, others_df], axis=0).reset_index(drop=True)
            else:
                rank_df = rank_df.sort_values("ProcessScore", ascending=ascending).reset_index(drop=True)

            rank_df = mechanical_properties.attach_quality_index(rank_df)

            # Save ranking CSVs
            ui_set_status("Saving ranking CSVs...")
            ui_set_progress(40)
            rank_csv   = os.path.join(folder, "process_ranking.csv")
            detail_csv = os.path.join(folder, "process_ranking_details.csv")
            rank_df.to_csv(rank_csv, index=False)
            detail_df.to_csv(detail_csv, index=False)
            print(f"Saved ranking to {rank_csv}")
            print(f"Saved ranking details to {detail_csv}")

            # Generate boxplots (one per property, with incremental progress)
            process_path_order = rank_df["Process Path"].tolist()
            props = list(reference_values.keys())
            total_steps = len(props) or 1
            ui_set_status("Generating static boxplots...")
            base_progress, end_progress = 45, 85
            for i, prop in enumerate(props, start=1):
                single_ref = {prop: reference_values[prop]}
                mechanical_properties.generate_boxplots(
                    dataframes=dataframes,
                    reference_values=single_ref,
                    thickness_min=thickness_min,
                    thickness_max=thickness_max,
                    output_folder=folder,
                    boxplot_size=(boxplot_width, boxplot_height),
                    process_path_order=process_path_order,
                )
                pct = base_progress + int((end_progress - base_progress) * (i / total_steps))
                ui_set_progress(pct)

            # Summary table
            ui_set_status("Computing & saving summary table...")
            ui_set_progress(92)
            summary_data = [
                mechanical_properties.compute_summary(df, fn.replace(".xlsx", ""))
                for fn, df in dataframes.items()
            ]
            summary_df = pd.DataFrame(summary_data)
            summary_df["Process Path"] = pd.Categorical(
                summary_df["Process Path"], categories=process_path_order, ordered=True
            )
            summary_df = summary_df.sort_values("Process Path").reset_index(drop=True)
            mechanical_properties.save_summary_as_image(
                summary_df, "summary_table.png", output_folder=folder
            )

            # Done
            ui_set_progress(100)
            ui_set_status("Analysis complete!")
            tab.after(0, messagebox.showinfo, "Success",
                      "Analysis complete! Output files saved in the input folder.")

            # Print score table to log
            view_cols = ["Rank", "Process Path", "ProcessScore", "QualityIndex"]
            view_cols = [c for c in view_cols if c in rank_df.columns]
            display_df = rank_df.copy()
            display_df["ProcessScore"] = display_df["ProcessScore"].map(lambda x: f"{x:.3f}")
            display_df["QualityIndex"] = display_df.get(
                "QualityIndex", pd.Series(dtype=float)
            ).map(lambda x: f"{x:.0f}" if pd.notna(x) else "")
            print("\n=== Quick View: Process Scores (normalized; caret=1.0, QI=100) ===")
            print(display_df[view_cols].to_string(index=False))

        except Exception as e:
            tab.after(0, messagebox.showerror, "Error", str(e))
            ui_set_status("Error occurred during analysis.")

    # ── Button actions ─────────────────────────────────────────────────────
    def run_analysis():
        folder = folder_var.get()
        try:
            thickness_min  = float(thickness_min_var.get())
            thickness_max  = float(thickness_max_var.get())
            boxplot_width  = float(boxplot_width_var.get())
            boxplot_height = float(boxplot_height_var.get())
        except ValueError:
            messagebox.showerror("Error", "Please enter valid numeric values.")
            return

        if not folder:
            messagebox.showerror("Error", "Please select an input folder.")
            return

        yp_min = parse_entry(yp_min_var)
        yp_max = parse_entry(yp_max_var)
        ts_min = parse_entry(ts_min_var)
        ts_max = parse_entry(ts_max_var)
        el_min = parse_entry(el_min_var)
        el_max = parse_entry(el_max_var)
        ascending = sort_order_var.get() == "Ascending"

        threading.Thread(
            target=run_analysis_worker,
            args=(
                folder,
                thickness_min, thickness_max,
                boxplot_width, boxplot_height,
                yp_min, yp_max, ts_min, ts_max, el_min, el_max,
                ascending,
            ),
            daemon=True,
        ).start()

    def run_line_graphs():
        folder = folder_var.get()
        try:
            thickness_min  = float(thickness_min_var.get())
            thickness_max  = float(thickness_max_var.get())
            plot_width     = float(boxplot_width_var.get())
            plot_height    = float(boxplot_height_var.get())
        except ValueError:
            messagebox.showerror("Error", "Please enter valid numeric values.")
            return

        if not folder:
            messagebox.showerror("Error", "Please select an input folder.")
            return

        yp_min = parse_entry(yp_min_var)
        yp_max = parse_entry(yp_max_var)
        ts_min = parse_entry(ts_min_var)
        ts_max = parse_entry(ts_max_var)
        el_min = parse_entry(el_min_var)
        el_max = parse_entry(el_max_var)

        def worker():
            try:
                ui_set_status("Processing Excel files...")
                ui_set_progress(10)
                reference_values = {
                    "YP (MPa)": {"min": yp_min, "max": yp_max, "xlabel": "Yield Strength (MPa)"},
                    "TS (MPa)": {"min": ts_min, "max": ts_max, "xlabel": "Tensile Strength (MPa)"},
                    "El %":     {"min": el_min, "max": el_max, "xlabel": "Elongation (%)"},
                }
                keywords = ["Thickness (mm)", "YP (MPa)", "TS (MPa)", "El %"]
                dataframes = mechanical_properties.process_excel_files(
                    folder, thickness_min, thickness_max, keywords
                )
                ui_set_status("Generating line graphs...")
                ui_set_progress(60)
                mechanical_properties.generate_line_graphs(
                    dataframes=dataframes,
                    reference_values=reference_values,
                    thickness_min=thickness_min,
                    thickness_max=thickness_max,
                    output_folder=folder,
                    plot_size=(plot_width, plot_height),
                )
                ui_set_progress(100)
                ui_set_status("Line graphs complete!")
                tab.after(0, messagebox.showinfo, "Success", "Line graphs generated successfully!")
            except Exception as e:
                tab.after(0, messagebox.showerror, "Error", str(e))
                ui_set_status("Error occurred during line graph generation.")

        threading.Thread(target=worker, daemon=True).start()

    def open_docs():
        import subprocess
        pdf_path = mechanical_properties.resource_path("docs.pdf")
        if not os.path.exists(pdf_path):
            messagebox.showerror("Error", f"File not found: {pdf_path}")
            return
        try:
            if sys.platform.startswith("win"):
                os.startfile(pdf_path)  # type: ignore[attr-defined]
            elif sys.platform.startswith("darwin"):
                subprocess.Popen(["open", pdf_path])
            else:
                subprocess.Popen(["xdg-open", pdf_path])
        except Exception as e:
            messagebox.showerror("Error", f"Could not open docs.pdf:\n{e}")

    btn_run .configure(command=run_analysis)
    btn_line.configure(command=run_line_graphs)
    btn_help.configure(command=open_docs)

    return tab
