
# gui/tab_excel_to_ppt.py

import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import ttkbootstrap as ttk

from logic import excel_to_ppt
from gui.theme import FONTS, COLORS


def create_excel_to_ppt_tab(notebook):
    """
    Excel → PowerPoint tab — redesigned UI, original logic preserved.

    Layout:
      1. Input card  (Excel file + Template PPTX, each with Browse button)
      2. Run button
      3. Footer: progress bar + log + watermark
    """
    tab = ttk.Frame(notebook)
    notebook.add(tab, text="Excel to Slides")
    tab.columnconfigure(0, weight=1)

    # ── State ──────────────────────────────────────────────────────────────
    excel_var = tk.StringVar()
    pptx_var  = tk.StringVar()

    # ── 1. Input Files ─────────────────────────────────────────────────────
    inputs_lf = ttk.LabelFrame(
        tab, text="  Input Files  ", padding=(10, 8), bootstyle="primary"
    )
    inputs_lf.grid(row=0, column=0, padx=12, pady=(12, 6), sticky="ew")
    inputs_lf.columnconfigure(1, weight=1)

    # Excel row
    ttk.Label(inputs_lf, text="Excel File:").grid(
        row=0, column=0, padx=(0, 8), pady=(0, 6), sticky="w"
    )
    ttk.Entry(inputs_lf, textvariable=excel_var).grid(
        row=0, column=1, padx=(0, 8), pady=(0, 6), sticky="ew"
    )
    ttk.Button(
        inputs_lf, text="Browse", bootstyle="outline-primary",
        command=lambda: excel_var.set(
            filedialog.askopenfilename(
                title="Select Excel file",
                filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")],
            )
        ),
    ).grid(row=0, column=2, pady=(0, 6))

    # Template PPTX row
    ttk.Label(inputs_lf, text="Template PPTX:").grid(
        row=1, column=0, padx=(0, 8), pady=(0, 4), sticky="w"
    )
    ttk.Entry(inputs_lf, textvariable=pptx_var).grid(
        row=1, column=1, padx=(0, 8), pady=(0, 4), sticky="ew"
    )
    ttk.Button(
        inputs_lf, text="Browse", bootstyle="outline-primary",
        command=lambda: pptx_var.set(
            filedialog.askopenfilename(
                title="Select PowerPoint template",
                filetypes=[("PowerPoint files", "*.pptx"), ("All files", "*.*")],
            )
        ),
    ).grid(row=1, column=2, pady=(0, 4))

    # ── 2. Run Button ──────────────────────────────────────────────────────
    btn_row = ttk.Frame(tab, padding=(12, 4, 12, 4))
    btn_row.grid(row=1, column=0, sticky="ew")
    btn_row.columnconfigure(0, weight=1)

    run_btn = ttk.Button(btn_row, text="Generate Slides", bootstyle="success")
    run_btn.grid(row=0, column=0, padx=4, pady=2, sticky="ew")

    # ── 3. Footer: progress bar + log + watermark ──────────────────────────
    footer = ttk.Frame(tab, padding=(12, 4, 12, 8))
    footer.grid(row=2, column=0, sticky="nsew")
    footer.columnconfigure(0, weight=1)
    footer.rowconfigure(1, weight=1)
    tab.rowconfigure(2, weight=1)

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
    def log(msg: str):
        log_text.insert(tk.END, msg + ("" if msg.endswith("\n") else "\n"))
        log_text.see(tk.END)

    def set_progress(val: int):
        progressbar["value"] = val

    # ── Run handler (original logic preserved) ─────────────────────────────
    def run_process():
        excel_file = excel_var.get().strip()
        pptx_file  = pptx_var.get().strip()
        if not excel_file or not pptx_file:
            messagebox.showerror(
                "Missing input",
                "Please select both the Excel file and the Template PPTX."
            )
            return

        set_progress(10)
        log("Starting Excel → PPT process...")

        try:
            result = excel_to_ppt.process_files(excel_file, pptx_file)
            if result:
                set_progress(100)
                log("Excel → PPT process completed successfully.")
                messagebox.showinfo("Success", "Slides created successfully.")
            else:
                set_progress(0)
                log("Excel → PPT process failed due to an error or column mismatch.")
        except Exception as e:
            set_progress(0)
            log(f"[ERROR] {e}")
            messagebox.showerror("Error", str(e))

    run_btn.configure(command=run_process)
    return tab
