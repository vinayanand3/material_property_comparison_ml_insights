
# presentation_builder.py

import os
import sys
import tkinter as tk
import ttkbootstrap as ttk
from ttkbootstrap.constants import BOTH, X, TOP, LEFT, W

from gui.tab_excel_to_ppt  import create_excel_to_ppt_tab
from gui.tab_mechanical    import create_mechanical_tab
from gui.tab_chemistry     import create_chemistry_tab
from gui.tab_copy_cad      import create_copy_cad_tab
from gui.tab_copy_boxplots import create_copy_boxplots_tab
from gui.tab_ml_insights   import create_ml_insights_tab
from gui.theme import APP_THEME, APP_TITLE, FONTS, COLORS, TAB_GEOMETRIES


def resource_path(relative_path: str) -> str:
    """Absolute path to resource; works in dev and in PyInstaller bundles."""
    try:
        base_path = sys._MEIPASS  # type: ignore[attr-defined]
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)


class CombinedGUI(ttk.Window):
    def __init__(self):
        super().__init__(title=APP_TITLE, themename=APP_THEME)

        self.resizable(True, True)
        self.minsize(680, 560)
        self.geometry("760x700")

        # Window icon (silently skipped if not found)
        icon_path = resource_path("assets/materials_engineering_icon.ico")
        try:
            self.iconbitmap(icon_path)
        except Exception:
            pass

        # ── Branded header bar ────────────────────────────────────────────
        self._build_header()

        # ── Notebook wrapper (adds comfortable padding around the notebook) ─
        nb_wrap = ttk.Frame(self, padding=(12, 4, 12, 12))
        nb_wrap.pack(fill=BOTH, expand=True)

        self.notebook = ttk.Notebook(nb_wrap, bootstyle="primary")
        self.notebook.pack(fill=BOTH, expand=True)

        # ── Register all tabs ─────────────────────────────────────────────
        create_excel_to_ppt_tab(self.notebook)
        create_mechanical_tab(self.notebook, self._noop_log, self._noop_progress)
        create_chemistry_tab(self.notebook, self._noop_log, self._noop_progress)
        create_copy_cad_tab(self.notebook, self._noop_log, self._noop_progress)
        create_copy_boxplots_tab(self.notebook, self._noop_log, self._noop_progress)
        create_ml_insights_tab(self.notebook, self._noop_log, self._noop_progress)

        self.notebook.bind("<<NotebookTabChanged>>", self._on_tab_change)

    # ── Header ────────────────────────────────────────────────────────────
    def _build_header(self):
        """Dark branded banner at the top of the window."""
        bar = tk.Frame(self, bg=COLORS["header_bg"], padx=16, pady=10)
        bar.pack(fill=X, side=TOP)

        # Circular "ME" badge (canvas-drawn)
        badge = tk.Canvas(
            bar, width=42, height=42,
            bg=COLORS["header_bg"], highlightthickness=0,
        )
        badge.pack(side=LEFT, padx=(0, 14))
        badge.create_oval(1, 1, 41, 41, fill=COLORS["accent"], outline="")
        badge.create_text(21, 21, text="ME", fill="white",
                          font=("Helvetica", 13, "bold"))

        # Title + subtitle stacked vertically
        text_col = tk.Frame(bar, bg=COLORS["header_bg"])
        text_col.pack(side=LEFT, fill="y")

        tk.Label(
            text_col,
            text="Materials Engineering",
            font=FONTS["header"],
            bg=COLORS["header_bg"],
            fg=COLORS["header_fg"],
        ).pack(anchor=W)

        tk.Label(
            text_col,
            text="Property Comparison Suite",
            font=FONTS["subheader"],
            bg=COLORS["header_bg"],
            fg=COLORS["header_sub"],
        ).pack(anchor=W)

    # ── Tab-change geometry preset ────────────────────────────────────────
    def _on_tab_change(self, event):
        name = event.widget.tab(event.widget.select(), "text")
        if name in TAB_GEOMETRIES:
            self.geometry(TAB_GEOMETRIES[name])

    # ── No-op callbacks (each tab manages its own log + progress bar) ─────
    def _noop_log(self, message: str):
        print(message)

    def _noop_progress(self, value: int):
        pass

    # Keep old attribute names for any external callers
    log = _noop_log
    set_progress = _noop_progress


if __name__ == "__main__":
    app = CombinedGUI()
    app.mainloop()
