# P&ID Analyzer DL-3.5

Upload the supported symbol legend and a P&ID drawing PDF. The app scans every drawing page, displays colored symbol boxes for review, and exports the combined quantities to Excel.

This package contains the DL-3.5 application, its matching trained model, Python dependencies, Linux packages for cloud hosting, and setup instructions.

| File | Purpose |
| --- | --- |
| `app_dl35.py` | Streamlit application, symbol scanning, visual review and Excel generation |
| `pid_symbols.onnx` | Matching trained symbol detector |
| `requirements.txt` | Python package versions |
| `packages.txt` | Linux packages for Streamlit Community Cloud |
| `.gitignore` | Keeps local environments, input PDFs and Excel exports out of Git |

Use Python 3.12. Keep the Python file and model in the same folder.

On Windows, extract the ZIP, open PowerShell inside the extracted `PID_Analyzer_DL35` folder, and run these commands.

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r .\requirements.txt
.\.venv\Scripts\python.exe -m streamlit run .\app_dl35.py
```

Open the Local URL printed in the terminal. Keep the terminal running while using the app.

For your existing `pid-analyzer-fresh` environment, place the extracted folder beside your `.venv` folder and run these commands from `pid-analyzer-fresh`.

```powershell
.\.venv\Scripts\python.exe -m pip install -r .\PID_Analyzer_DL35\requirements.txt
.\.venv\Scripts\python.exe -m streamlit run .\PID_Analyzer_DL35\app_dl35.py
```

For GitHub and Streamlit Community Cloud, upload the extracted project files to the repository root, choose `main` as the branch, `app_dl35.py` as the main file, and Python 3.12 in Advanced settings. `packages.txt` installs Tesseract and the OpenCV system libraries on Linux. On Windows, install Tesseract separately to enable the optional fallback OCR.

DL-3.5 uses the supplied project legend and matching model. Its Drawing review allows inspection, zooming and filtering. Review the marked symbols and quantity table against the original drawing before using the Excel report. Detection coverage and size reading depend on the drawing quality and supported symbol classes.
