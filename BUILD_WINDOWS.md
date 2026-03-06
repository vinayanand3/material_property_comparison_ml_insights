# Build & Distribute (Windows EXE)

This project now runs through `pywebview` (`app.py`) with HTML/CSS/JS frontend and unchanged Python logic modules.

## 1) Install dependencies (on build machine)
```bash
pip install -r logic/requirements.txt
pip install pyinstaller
```

## 2) Build single-file EXE
Run from the `property_comparison/` folder:
```bash
pyinstaller --onefile --noconsole app.py \
  --icon "assets/materials_engineering_icon.ico" \
  --add-data "web;web" \
  --add-data "logic;logic" \
  --add-data "USER_GUIDE.html;." \
  --name "MaterialsEngineering"
```

Output:
- `dist/MaterialsEngineering.exe`

## 3) Distribute to team
Share only:
- `dist/MaterialsEngineering.exe`

Users can run it directly on Windows 10/11.

## 4) Notes
- Backend formulas/calculations remain in `logic/*` and are unchanged.
- Frontend behavior is implemented in `web/index.html`, `web/css/styles.css`, and `web/js/app.js`.
- The Windows EXE icon comes from `assets/materials_engineering_icon.ico`.
- If a user is missing Edge WebView2 runtime, install it once via Microsoft Evergreen installer.
