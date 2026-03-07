"""
app.py — pywebview entry point for Materials Engineering Property Comparison Suite.

Run from the property_comparison/ directory:
    python app.py

PyInstaller build (Windows):
    pyinstaller --onefile --noconsole app.py \
        --icon "assets/materials_engineering_icon.ico" \
        --add-data "web;web" \
        --add-data "logic;logic" \
        --add-data "template.pptx;." \
        --add-data "model_parts_list.xlsx;." \
        --add-data "parts_identifier.xlsx;." \
        --add-data "NX_CAD_related;NX_CAD_related" \
        --add-data "USER_GUIDE.html;." \
        --name "MaterialsEngineering"
"""

import multiprocessing
import os
import sys

import webview

from api import API


def resource_path(relative_path: str) -> str:
    """Resolve path to a bundled resource; works in dev and PyInstaller."""
    try:
        base = sys._MEIPASS  # type: ignore[attr-defined]
    except AttributeError:
        base = os.path.abspath(".")
    return os.path.join(base, relative_path)


def main() -> None:
    api = API()

    window = webview.create_window(
        title="Materials Engineering  ·  Property Comparison Suite",
        url=resource_path("web/index.html"),
        js_api=api,
        width=1200,
        height=800,
        min_size=(960, 640),
        resizable=True,
        text_select=False,
        background_color="#0F172A",   # matches header while page loads
    )
    api.window = window

    # http_server=True serves files via a local HTTP server, which avoids
    # CORS/file-protocol issues in some Edge WebView2 configurations.
    webview.start(debug=False, http_server=True)


if __name__ == "__main__":
    multiprocessing.freeze_support()   # required for PyInstaller --onefile
    main()
