# Build Windows EXE

Use this guide to build `MaterialsEngineering.exe` on a Windows machine from the source repository.

## Prerequisites

Before you start, make sure the Windows build machine has:

- Git installed
- Python installed
- Microsoft Edge WebView2 runtime available on Windows
- Permission to install Python packages in a virtual environment

Build reference notes:

- The app was built using `Python 3.13.12`
- Packaging was constrained to `pyinstaller==6.11.1`
- Build on Windows if you want a Windows `.exe`

## 1. Open the project in VS Code

Open the project folder in VS Code on the Windows machine.

## 2. Open a terminal in the project root

Run all remaining commands from the folder that contains:

- `app.py`
- `api.py`
- `assets\`
- `logic\`
- `web\`
- `USER_GUIDE.html`

You can verify with:

```powershell
dir
```

## 3. Create a virtual environment

Recommended on Windows:

```powershell
py -3.13 -m venv .venv
```

If `py -3.13` is not available but Python 3.13.12 is installed differently, use:

```powershell
python -m venv .venv
```

## 4. Activate the virtual environment

In PowerShell:

```powershell
.venv\Scripts\Activate.ps1
```

In Command Prompt:

```cmd
.venv\Scripts\activate
```

After activation, your terminal should show the virtual environment name, usually `(.venv)`.

## 5. Upgrade pip

```powershell
python -m pip install --upgrade pip
```

## 6. Install project dependencies

```powershell
pip install -r logic\requirements.txt
```

## 7. Install the required PyInstaller tooling

Use the exact PyInstaller version below, and reinstall the companion hooks package at the same time:

```powershell
pip install --force-reinstall pyinstaller==6.11.1 pyinstaller-hooks-contrib
```

Why this matters:

- PyInstaller’s own documentation says `pyinstaller` and `pyinstaller-hooks-contrib` should be kept approximately in sync
- using the venv-installed module avoids accidentally picking up a different global PyInstaller executable

## 8. Verify key package versions

```powershell
python --version
pip show pyinstaller pyinstaller-hooks-contrib
```

Expected:

- Python should report `3.13.12` if you are matching the build reference environment
- PyInstaller should report `6.11.1`
- `pyinstaller-hooks-contrib` should be present in the same virtual environment

## 9. Run the app once before packaging

```powershell
python app.py
```

Confirm the following before building:

- The app window opens
- Sidebar navigation works
- The Help section opens the guide
- File and folder dialogs open correctly
- At least one workflow runs successfully

Close the app after the sanity check.

## 10. Clean old build artifacts if they exist

If you have built the app before, remove old packaging output first:

```powershell
rmdir /s /q build
rmdir /s /q dist
del /q MaterialsEngineering.spec
```

If a file or folder is missing, Windows may show a message. That is fine.

## 11. Run PyInstaller

Run this exact PowerShell command from the project root:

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

What this does:

- `--onefile` creates a single executable
- `--noconsole` hides the terminal window for end users
- `--icon` sets the app icon
- `--add-data` bundles the frontend, logic modules, templates, NX scripts, and guide file
- `--hidden-import` forces a NumPy internal module that may otherwise be missed
- `--collect-submodules` ensures NumPy and Pandas internals are bundled into the EXE
- `--name` sets the final executable name

## 12. Wait for the build to finish

If the build succeeds, PyInstaller will create:

- `build\`
- `dist\`
- `MaterialsEngineering.spec`

The final executable will be:

```text
dist\MaterialsEngineering.exe
```

## 13. Test the generated EXE on the build machine

Double-click:

```text
dist\MaterialsEngineering.exe
```

Verify:

- The app opens without Python installed in the command being used
- The window layout looks correct
- The Help section opens the embedded user guide
- Mechanical and Chemistry tabs still run
- PowerPoint workflows still open file dialogs correctly

## 14. Distribute the EXE

Share this file:

```text
dist\MaterialsEngineering.exe
```

Typical sharing options:

- OneDrive
- Teams
- SharePoint
- Internal shared drive

## 15. Recommended final validation

Before sending it broadly, test the EXE on another Windows machine if possible.

That helps confirm:

- WebView2 is available
- The EXE launches outside your development machine
- No local-path assumptions slipped into the build

## Troubleshooting

### Build fails because PyInstaller is missing

Make sure the virtual environment is activated, then run:

```powershell
pip install pyinstaller==6.11.1
```

### Build fails because dependencies are missing

Reinstall requirements:

```powershell
pip install -r logic\requirements.txt
```

### The EXE builds but does not launch

Check:

- You built on Windows
- WebView2 runtime is installed
- `web\`, `logic\`, and `USER_GUIDE.html` were included in the PyInstaller command exactly as shown

If the startup error mentions `pyi_rth_mplconfig` and `DLL load failed while importing _ctypes`:

1. Confirm the venv itself can import the required modules before packaging:

```powershell
python -c "import ctypes, matplotlib; print('ctypes and matplotlib OK')"
```

2. Reinstall PyInstaller and its hooks package together in the same venv:

```powershell
pip uninstall -y pyinstaller pyinstaller-hooks-contrib
pip install --force-reinstall pyinstaller==6.11.1 pyinstaller-hooks-contrib
```

3. Rebuild using the venv-qualified command:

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

4. If the rebuilt EXE still fails with `_ctypes`, treat it as a missing dependent DLL on that Windows/Python environment and repair or reinstall the official CPython installation before rebuilding.

### The app launches but looks broken

Usually this means the build command missed one of the `--add-data` arguments or the build was run from the wrong folder.

### Rebuilding after code changes

After UI or Python changes:

1. Pull the latest repo changes.
2. Activate `.venv`.
3. Reinstall dependencies if `logic\requirements.txt` changed.
4. Delete old `build\`, `dist\`, and `.spec` artifacts.
5. Run the same PyInstaller command again.
