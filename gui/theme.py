"""
gui/theme.py
------------
Centralized visual-design constants for the Materials Engineering GUI.

Import in each tab module::

    from gui.theme import APP_THEME, APP_TITLE, FONTS, COLORS, TAB_GEOMETRIES

Requires:  ttkbootstrap >= 1.10  (install: pip install ttkbootstrap)
"""

# ── ttkbootstrap theme ─────────────────────────────────────────────────────
APP_THEME = "flatly"          # clean light theme with blue accents
APP_TITLE = "Materials Engineering  ·  Property Comparison Suite"

# ── Typography ─────────────────────────────────────────────────────────────
FONTS = {
    "header":    ("Helvetica", 16, "bold"),   # main window title
    "subheader": ("Helvetica", 9),            # subtitle below title
    "section":   ("Helvetica", 10, "bold"),   # LabelFrame labels (not used directly)
    "label":     ("Helvetica", 10),           # body labels / entry fields
    "log":       ("Courier New", 9),          # monospace log text
    "watermark": ("Helvetica", 8),            # bottom-right attribution
    "status":    ("Helvetica", 9, "italic"),  # status messages
}

# ── Colour palette ─────────────────────────────────────────────────────────
COLORS = {
    # Header bar
    "header_bg":  "#1F2D3D",   # dark navy
    "header_fg":  "#FFFFFF",   # white title text
    "header_sub": "#95A5A6",   # muted subtitle
    "accent":     "#2780E3",   # brand blue (matches flatly primary)

    # Log / console area
    "log_bg":     "#F8FAFC",   # near-white background
    "log_fg":     "#1E293B",   # dark slate text

    # Miscellaneous
    "watermark":  "#9CA3AF",   # muted gray
    "separator":  "#DEE2E6",   # light divider
}

# ── Per-tab initial window sizes ───────────────────────────────────────────
TAB_GEOMETRIES = {
    "Excel to Slides":         "740x520",
    "Mechanical Properties":   "760x800",
    "Chemistry Properties":    "760x760",
    "Copy CAD to Slides":      "760x600",
    "Copy Boxplots to Slides": "760x600",
    "ML Insights":             "760x820",
}
