# Windows Build Steps

Use this process to build a distributable `MaterialsEngineering.exe` for non-technical users.

## 1. Get the project onto a Windows machine

- Clone the repository or copy the project folder to Windows.
- Open the `property_comparison` folder in VS Code.

## 2. Switch to the correct branch

```bash
git checkout feature/pywebview-migration
git pull
```

## 3. Open a terminal in VS Code

- In VS Code, go to `Terminal` -> `New Terminal`.

## 4. Create a virtual environment

```bash
py -3 -m venv .venv
```

## 5. Activate the virtual environment

```bash
.venv\Scripts\activate
```

## 6. Install project dependencies

```bash
pip install -r logic\requirements.txt
```

## 7. Install PyInstaller tooling

```bash
pip install --force-reinstall pyinstaller==6.11.1 pyinstaller-hooks-contrib
```

## 8. Confirm you are in the correct folder

You should be in the folder that contains:

- `app.py`
- `api.py`
- `assets\`
- `web\`
- `logic\`
- `USER_GUIDE.html`

Check with:

```bash
dir
```

## 9. Run the app once before building

```bash
python app.py
```

Verify:

1. The app opens.
2. Sidebar navigation works.
3. The `Help` section opens the user guide.
4. At least one workflow runs successfully.

## 10. Build the executable

Run this exact command:

```powershell
python -m PyInstaller --onefile --noconsole app.py `
  --icon "assets/materials_engineering_icon.ico" `
  --add-data "web;web" `
  --add-data "logic;logic" `
  --add-data "template.pptx;." `
  --add-data "model_parts_list.xlsx;." `
  --add-data "parts.csv;." `
  --add-data "NX_CAD_related;NX_CAD_related" `
  --add-data "USER_GUIDE.html;." `
  --hidden-import "numpy._core._exceptions" `
  --collect-submodules "numpy" `
  --collect-submodules "pandas" `
  --name "MaterialsEngineering"
```

This uses the dedicated app icon at:

- `assets\materials_engineering_icon.ico`

## 11. Wait for the build to finish

If successful, PyInstaller will create:

- `build\`
- `dist\`

## 12. Find the distributable executable

The final app will be here:

- `dist\MaterialsEngineering.exe`

## 13. Test the executable locally

Double-click:

- `dist\MaterialsEngineering.exe`

Check:

1. The app launches.
2. File and folder dialogs work.
3. Mechanical tab works.
4. Chemistry tab works.
5. Help opens the guide.
6. PowerPoint workflows still run.

## 14. Test on a clean Windows machine

Copy only:

- `MaterialsEngineering.exe`

Then test on a machine that does not have your Python development environment.

## 15. Share it with your team

Distribute:

- `dist\MaterialsEngineering.exe`

through one of:

- OneDrive
- Teams
- SharePoint
- Internal shared drive

## Notes

- First launch may be slower because `--onefile` unpacks itself.
- Windows Defender may warn on unsigned executables.
- If you change the app later, rebuild and redistribute the new executable.

## Recommended folder layout before build

```text
property_comparison\
  app.py
  api.py
  USER_GUIDE.html
  web\
  logic\
```

## If the build fails

Common fixes:

1. Delete `build\` and `dist\`, then rebuild.
2. Make sure the virtual environment is activated.
3. Make sure you are on `feature/pywebview-migration`.
4. Make sure `pyinstaller` and `pyinstaller-hooks-contrib` are installed inside the virtual environment.
5. If the EXE fails at startup with `pyi_rth_mplconfig` / `_ctypes`, run `python -c "import ctypes, matplotlib; print('ok')"` inside the venv before rebuilding.
