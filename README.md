# Application Transfers RDA

This project converts `Adjustment_RDA_15min.ipynb` into a local Streamlit application for processing RDA transfer adjustments.

## Run from source

```powershell
python -m pip install -r requirements.txt
python launcher.py
```

Or double-click:

```text
run_app.bat
```

## Build the Windows executable

```powershell
.\build_exe.bat
```

The executable is created at:

```text
dist\Application Transfers RDA.exe
```

`templates\les_fishier_models.zip` is bundled into the executable, so the app can still offer the template ZIP after the exe is moved to another folder.

## Usage

1. Upload the raw RDA `.xlsx` or `.csv`.
2. Select the setup values.
3. If whitelist transfer is enabled, upload the clients/collabs mapping workbook.
4. Click `Run adjustment`.
5. Download the full ZIP package or individual adjusted RDA file.

Outputs are written under the local `outputs\` folder.
