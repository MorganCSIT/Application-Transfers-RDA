# RDA Streamlit App

This project converts `Adjustment_RDA_15min.ipynb` into a local Streamlit application.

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

The executable opens Streamlit in its own desktop window. It still runs a local
Streamlit server in the background, but it does not open a browser tab.

`templates\les_fishier_models.zip` is bundled into the executable, so the app can
still offer the template ZIP after the exe is moved to another folder.

## Usage

1. Upload the raw RDA `.xlsx` or `.csv`.
2. Select the same setup values previously used in the Colab form.
3. If whitelist transfer is enabled, upload the clients/collabs mapping workbook.
4. Click `Run adjustment`.
5. Download the full ZIP package or individual adjusted RDA file.

Outputs are also written under the local `outputs\` folder.
