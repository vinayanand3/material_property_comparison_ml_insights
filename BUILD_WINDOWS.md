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

## 1. Open the project on the Windows machine

If you do not already have the repo on the Windows laptop:

```powershell
git clone https://github.com/vinayanand3/material_property_comparison_ml_insights.git
cd material_property_comparison_ml_insights
```

If you already cloned it earlier:

```powershell
cd material_property_comparison_ml_insights
git pull origin main
```

## 2. Confirm you are on the correct branch

```powershell
git branch
```

You should be on:

```text
main
```

If not, switch and update:

```powershell
git checkout main
git pull origin main
```

## 3. Open a terminal in the project root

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

## 4. Create a virtual environment

Recommended on Windows:

```powershell
py -3.13 -m venv .venv
```

If `py -3.13` is not available but Python 3.13.12 is installed differently, use:

```powershell
python -m venv .venv
```

## 5. Activate the virtual environment

In PowerShell:

```powershell
.venv\Scripts\Activate.ps1
```

In Command Prompt:

```cmd
.venv\Scripts\activate
```

After activation, your terminal should show the virtual environment name, usually `(.venv)`.

## 6. Upgrade pip

```powershell
python -m pip install --upgrade pip
```

## 7. Install project dependencies

```powershell
pip install -r logic\requirements.txt
```

## 8. Install the required PyInstaller version

Use the exact version below:

```powershell
pip install pyinstaller==6.11.1
```

## 9. Verify key package versions

```powershell
python --version
pip show pyinstaller
```

Expected:

- Python should report `3.13.12` if you are matching the build reference environment
- PyInstaller should report `6.11.1`

## 10. Run the app once before packaging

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

## 11. Clean old build artifacts if they exist

If you have built the app before, remove old packaging output first:

```powershell
rmdir /s /q build
rmdir /s /q dist
del /q MaterialsEngineering.spec
```

If a file or folder is missing, Windows may show a message. That is fine.

## 12. Run PyInstaller

Run this exact command from the project root:

```cmd
pyinstaller --onefile --noconsole app.py ^
  --icon "assets/materials_engineering_icon.ico" ^
  --add-data "web;web" ^
  --add-data "logic;logic" ^
  --add-data "USER_GUIDE.html;." ^
  --name "MaterialsEngineering"
```

What this does:

- `--onefile` creates a single executable
- `--noconsole` hides the terminal window for end users
- `--icon` sets the app icon
- `--add-data` bundles the frontend, logic modules, and guide file
- `--name` sets the final executable name

## 13. Wait for the build to finish

If the build succeeds, PyInstaller will create:

- `build\`
- `dist\`
- `MaterialsEngineering.spec`

The final executable will be:

```text
dist\MaterialsEngineering.exe
```

## 14. Test the generated EXE on the build machine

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

## 15. Distribute the EXE

Share this file:

```text
dist\MaterialsEngineering.exe
```

Typical sharing options:

- OneDrive
- Teams
- SharePoint
- Internal shared drive

## 16. Recommended final validation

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

### The app launches but looks broken

Usually this means the build command missed one of the `--add-data` arguments or the build was run from the wrong folder.

### Rebuilding after code changes

After UI or Python changes:

1. Pull the latest repo changes.
2. Activate `.venv`.
3. Reinstall dependencies if `logic\requirements.txt` changed.
4. Delete old `build\`, `dist\`, and `.spec` artifacts.
5. Run the same PyInstaller command again.
