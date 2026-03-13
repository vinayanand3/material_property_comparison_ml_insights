
# gui/tab_copy_cad.py

import threading
import logging
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import ttkbootstrap as ttk

from logic import Copy_CAD_to_presentation as cad_logic
from gui.theme import FONTS, COLORS


class TkLogHandler(logging.Handler):
    """Bridge Python logging records into the tab's log window (thread-safe)."""
    def __init__(self, post_fn):
        super().__init__()
        self.post_fn = post_fn

    def emit(self, record):
        try:
            self.post_fn(self.format(record))
        except Exception:
            pass


def create_copy_cad_tab(notebook, *_callbacks_unused):
    """
    Copy CAD to Slides tab — redesigned UI, original logic preserved.

    Sections:
      1. Inputs  (Input PPTX + Images Folder)
      2. Options  (Log Level)
      3. Run button
      4. Footer: status label + progress bar + log + watermark
    """
    tab = ttk.Frame(notebook)
    notebook.add(tab, text="Copy CAD to Slides")
    tab.columnconfigure(0, weight=1)

    # ── State ──────────────────────────────────────────────────────────────
    pptx_in_var    = tk.StringVar()
    img_dir_var    = tk.StringVar()
    log_level_var  = tk.StringVar(value="INFO")
    status_var     = tk.StringVar(value="Idle")

    # ── 1. Inputs ──────────────────────────────────────────────────────────
    io_lf = ttk.LabelFrame(
        tab, text="  Inputs  ", padding=(10, 8), bootstyle="primary"
    )
    io_lf.grid(row=0, column=0, padx=12, pady=(12, 6), sticky="ew")
    io_lf.columnconfigure(1, weight=1)

    # Input PPTX
    ttk.Label(io_lf, text="Input PPTX:").grid(row=0, column=0, padx=(0, 8), pady=(0, 6), sticky="w")
    ttk.Entry(io_lf, textvariable=pptx_in_var).grid(row=0, column=1, padx=(0, 8), pady=(0, 6), sticky="ew")
    ttk.Button(
        io_lf, text="Browse", bootstyle="outline-primary",
        command=lambda: pptx_in_var.set(
            filedialog.askopenfilename(filetypes=[("PowerPoint Files", "*.pptx")])
        ),
    ).grid(row=0, column=2, pady=(0, 6))

    # Images Folder
    ttk.Label(io_lf, text="Images Folder:").grid(row=1, column=0, padx=(0, 8), pady=(0, 4), sticky="w")
    ttk.Entry(io_lf, textvariable=img_dir_var).grid(row=1, column=1, padx=(0, 8), pady=(0, 4), sticky="ew")
    ttk.Button(
        io_lf, text="Browse", bootstyle="outline-primary",
        command=lambda: img_dir_var.set(filedialog.askdirectory()),
    ).grid(row=1, column=2, pady=(0, 4))

    # ── 2. Options ─────────────────────────────────────────────────────────
    opt_lf = ttk.LabelFrame(
        tab, text="  Options  ", padding=(10, 6), bootstyle="secondary"
    )
    opt_lf.grid(row=1, column=0, padx=12, pady=6, sticky="ew")
    opt_lf.columnconfigure(1, weight=1)

    ttk.Label(opt_lf, text="Log Level:").grid(row=0, column=0, padx=(0, 8), pady=4, sticky="w")
    ttk.Combobox(
        opt_lf, textvariable=log_level_var,
        values=["DEBUG", "INFO", "WARNING", "ERROR"], state="readonly", width=12,
    ).grid(row=0, column=1, pady=4, sticky="w")

    # ── 3. Run Button ──────────────────────────────────────────────────────
    btn_row = ttk.Frame(tab, padding=(12, 4, 12, 4))
    btn_row.grid(row=2, column=0, sticky="ew")
    btn_row.columnconfigure(0, weight=1)

    btn_run = ttk.Button(btn_row, text="Insert CAD Screenshots", bootstyle="success")
    btn_run.grid(row=0, column=0, padx=4, pady=2, sticky="ew")

    # ── 4. Footer: status + progress + log + watermark ────────────────────
    footer = ttk.Frame(tab, padding=(12, 4, 12, 8))
    footer.grid(row=3, column=0, sticky="nsew")
    footer.columnconfigure(0, weight=1)
    footer.rowconfigure(2, weight=1)
    tab.rowconfigure(3, weight=1)

    # Status label
    ttk.Label(
        footer, textvariable=status_var,
        font=FONTS["status"], bootstyle="info"
    ).grid(row=0, column=0, sticky="w", pady=(0, 4))

    # Progress row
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
    progressbar["value"] = 0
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

    def ui_set_status(msg: str):
        tab.after(0, status_var.set, msg)

    def set_progress(val: int):
        tab.after(0, lambda: progressbar.configure(value=val))

    # ── Worker (original logic preserved) ─────────────────────────────────
    def run_worker(pptx_in: Path, img_dir: Path):
        try:
            cad_logic.setup_logging(log_level_var.get())
            handler = TkLogHandler(log)
            handler.setFormatter(logging.Formatter(
                "%(asctime)s %(levelname)-7s %(message)s", datefmt="%H:%M:%S"
            ))
            lg = logging.getLogger("pptx_inserter")
            lg.addHandler(handler)
            lg.propagate = False

            pptx_out = pptx_in.with_name(f"{pptx_in.stem}_inserted_cad.pptx")

            ui_set_status("Processing…")
            set_progress(5)

            rc = cad_logic.process_presentation(
                pptx_in=pptx_in,
                pptx_out=pptx_out,
                img_dir=img_dir,
                target_header="Part Number ",
                default_single_target="LH",
            )

            set_progress(100 if rc == 0 else 90)
            ui_set_status("Completed" if rc == 0 else "Completed with issues")

            if rc == 0:
                tab.after(0, messagebox.showinfo, "Success", f"Updated deck saved:\n{pptx_out}")
                log(f"Saved output: {pptx_out}")
            else:
                tab.after(0, messagebox.showwarning, "Partial",
                          "Finished with issues — see log for details.")

        except Exception as e:
            set_progress(0)
            ui_set_status("Error")
            tab.after(0, messagebox.showerror, "Error", str(e))
            log(f"[ERROR] {e}")

    def run():
        pptx_in = Path(pptx_in_var.get().strip())
        img_dir = Path(img_dir_var.get().strip())

        if not pptx_in.exists():
            messagebox.showerror("Error", f"Input PPTX not found:\n{pptx_in}")
            status_var.set("Error")
            return
        if not img_dir.exists():
            messagebox.showerror("Error", f"Images folder not found:\n{img_dir}")
            status_var.set("Error")
            return

        threading.Thread(target=run_worker, args=(pptx_in, img_dir), daemon=True).start()

    btn_run.configure(command=run)
    return tab
