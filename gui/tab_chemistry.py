
# gui/tab_chemistry.py

import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import ttkbootstrap as ttk

from logic import chemistry_comparison
from gui.theme import FONTS, COLORS


def create_chemistry_tab(notebook, *_callbacks_unused):
    """
    Chemistry Properties tab — redesigned UI, original logic preserved.

    Sections:
      1. Input Folder
      2. Boxplot Size
      3. Reference Values for Elements
      4. Action buttons (Boxplots | Stat Lines | Summary Table)
      5. Footer: progress bar + log + watermark
    """
    tab = ttk.Frame(notebook)
    notebook.add(tab, text="Chemistry Properties")
    tab.columnconfigure(0, weight=1)

    # ── State variables ────────────────────────────────────────────────────
    folder_var       = tk.StringVar()
    boxplot_width_var  = tk.StringVar(value="5")
    boxplot_height_var = tk.StringVar(value="5")
    status_var       = tk.StringVar()

    # Optional reference values for each chemical element
    ref_vars = {elem: tk.StringVar() for elem in ["C", "Si", "Mn", "P", "S", "Ceq"]}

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

    # ── 2. Boxplot Size ────────────────────────────────────────────────────
    size_lf = ttk.LabelFrame(
        tab, text="  Boxplot Size  (W x H)  ", padding=(10, 6), bootstyle="secondary"
    )
    size_lf.grid(row=1, column=0, padx=12, pady=6, sticky="ew")
    for i in range(4):
        size_lf.columnconfigure(i, weight=1)

    ttk.Label(size_lf, text="Width:").grid(row=0, column=0, padx=6, pady=4, sticky="w")
    ttk.Entry(size_lf, textvariable=boxplot_width_var).grid(row=0, column=1, padx=6, pady=4, sticky="ew")
    ttk.Label(size_lf, text="Height:").grid(row=0, column=2, padx=6, pady=4, sticky="w")
    ttk.Entry(size_lf, textvariable=boxplot_height_var).grid(row=0, column=3, padx=6, pady=4, sticky="ew")

    # ── 3. Reference Values for Elements ──────────────────────────────────
    ref_lf = ttk.LabelFrame(
        tab, text="  Reference Values for Elements  (optional)  ",
        padding=(10, 6), bootstyle="secondary"
    )
    ref_lf.grid(row=2, column=0, padx=12, pady=6, sticky="ew")
    # Two-column grid: label | entry | label | entry (pairs)
    elements = ["C", "Si", "Mn", "P", "S", "Ceq"]
    for i in range(4):
        ref_lf.columnconfigure(i, weight=1)

    for idx, elem in enumerate(elements):
        row_i = idx // 2
        col_offset = (idx % 2) * 2  # 0 or 2
        ttk.Label(ref_lf, text=f"{elem}:").grid(
            row=row_i, column=col_offset, padx=6, pady=3, sticky="w"
        )
        ttk.Entry(ref_lf, textvariable=ref_vars[elem]).grid(
            row=row_i, column=col_offset + 1, padx=6, pady=3, sticky="ew"
        )

    # ── 4. Action Buttons ──────────────────────────────────────────────────
    btn_row = ttk.Frame(tab, padding=(12, 4, 12, 4))
    btn_row.grid(row=3, column=0, sticky="ew")
    btn_row.columnconfigure((0, 1, 2), weight=1)

    btn_box  = ttk.Button(btn_row, text="Generate Boxplots",     bootstyle="success")
    btn_stat = ttk.Button(btn_row, text="Generate Stat Lines",   bootstyle="outline-success")
    btn_sum  = ttk.Button(btn_row, text="Generate Summary Table", bootstyle="outline-info")

    btn_box .grid(row=0, column=0, padx=4, pady=2, sticky="ew")
    btn_stat.grid(row=0, column=1, padx=4, pady=2, sticky="ew")
    btn_sum .grid(row=0, column=2, padx=4, pady=2, sticky="ew")

    # ── 5. Footer: progress bar + log window + watermark ──────────────────
    footer = ttk.Frame(tab, padding=(12, 4, 12, 8))
    footer.grid(row=4, column=0, sticky="nsew")
    footer.columnconfigure(0, weight=1)
    footer.rowconfigure(1, weight=1)
    tab.rowconfigure(4, weight=1)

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

    # ── Button actions (original logic preserved) ──────────────────────────
    def run_boxplot():
        folder = folder_var.get()
        if not folder:
            messagebox.showerror("Error", "Please select an input folder.")
            return
        try:
            width  = float(boxplot_width_var.get())
            height = float(boxplot_height_var.get())
        except ValueError:
            messagebox.showerror("Error", "Please enter valid numeric values for boxplot size.")
            return

        status_var.set("Generating boxplots...")
        set_progress(50)
        try:
            dataframes = chemistry_comparison.process_excel_files(folder)
            elements   = ["c", "si", "mn", "p", "s", "ceq"]
            chemistry_comparison.generate_seaborn_boxplots_for_elements(
                dataframes, elements, folder, (width, height)
            )
            set_progress(100)
            status_var.set("Boxplot generation complete!")
            log("Boxplots generated successfully.")
            messagebox.showinfo("Success", "Boxplots generated successfully!")
        except Exception as e:
            messagebox.showerror("Error", str(e))
            status_var.set("Error during boxplot generation.")
            log(f"[ERROR] {e}")

    def run_statline():
        folder = folder_var.get()
        if not folder:
            messagebox.showerror("Error", "Please select an input folder.")
            return
        try:
            width  = float(boxplot_width_var.get())
            height = float(boxplot_height_var.get())
        except ValueError:
            messagebox.showerror("Error", "Please enter valid numeric values for boxplot size.")
            return

        ref_values = {
            elem.lower(): float(ref_vars[elem].get()) if ref_vars[elem].get().strip() else None
            for elem in ref_vars
        }

        status_var.set("Generating stat-line plots...")
        set_progress(30)
        try:
            dataframes = chemistry_comparison.process_excel_files(folder)
            elements   = ["c", "si", "mn", "p", "s", "ceq"]
            for elem in elements:
                chemistry_comparison.generate_stat_lines_for_element(
                    dataframes=dataframes,
                    element=elem,
                    ref_value=ref_values.get(elem),
                    output_folder=folder,
                    plot_size=(width, height),
                )
            set_progress(100)
            status_var.set("Stat-line plots complete!")
            log("Stat-line plots generated successfully.")
            messagebox.showinfo("Success", "Stat-line plots generated successfully!")
        except Exception as e:
            messagebox.showerror("Error", str(e))
            status_var.set("Error during stat-line generation.")
            log(f"[ERROR] {e}")

    def run_summary():
        folder = folder_var.get()
        if not folder:
            messagebox.showerror("Error", "Please select an input folder.")
            return

        status_var.set("Generating summary table...")
        set_progress(70)
        try:
            dataframes = chemistry_comparison.process_excel_files(folder)
            summary_df = chemistry_comparison.create_summary_table(dataframes)
            formatted  = chemistry_comparison.format_summary_table_uniform_decimals(summary_df)
            chemistry_comparison.save_summary_as_image(
                formatted, "chemical_summary_table.png", output_folder=folder
            )
            set_progress(100)
            status_var.set("Summary table complete!")
            log("Summary table generated successfully.")
            messagebox.showinfo("Success", "Summary table generated successfully!")
        except Exception as e:
            messagebox.showerror("Error", str(e))
            status_var.set("Error during summary table generation.")
            log(f"[ERROR] {e}")

    btn_box .configure(command=run_boxplot)
    btn_stat.configure(command=run_statline)
    btn_sum .configure(command=run_summary)

    return tab
