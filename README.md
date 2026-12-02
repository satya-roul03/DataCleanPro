# DataCleaner Pro

A light-themed data cleaning application with two interfaces:
- **Desktop:** Tkinter (`desktop_app.py`)
- **Web:** Streamlit (`web_app.py`)

Shared cleaning and profiling logic lives in `app_core.py`.

## Features
- Import CSV, XLSX and XLS files
- Excel sheet selection
- Dataset preview and profiling
- Missing-value treatment, duplicate removal, column-name standardization
- Text cleanup, data-type conversion, column removal
- IQR outlier capping/removal and negative-value filtering
- Undo last operation and reset to original
- Automatic issue suggestions
- Email, phone and date validation
- Charts and descriptive statistics (web interface)
- Export cleaned CSV/Excel and cleaning report

## Install (Windows 10/11)

1. Install Python 3.10 or newer from https://www.python.org/downloads/
2. During installation, enable **Add Python to PATH**.
3. Extract this ZIP to a normal folder.
4. Open Command Prompt in that folder.
5. Create and activate a virtual environment:

```bat
py -m venv .venv
.venv\Scripts\activate
```

6. Install dependencies:

```bat
python -m pip install --upgrade pip
pip install -r requirements.txt
```

## Run desktop version

```bat
python desktop_app.py
```

Or double-click `run_desktop.bat`.

## Run web version

```bat
python -m streamlit run web_app.py
```

Or double-click `run_web.bat`. The app opens in your browser, usually at `http://localhost:8501`.

## Important notes
- Desktop preview displays up to 500 rows; web preview displays up to 1,000 rows. Cleaning operations work on the full dataset held in memory.
- One million rows can be workable depending on column count, file format and available RAM. Large Excel workbooks can require substantial memory. For very large data, CSV is generally more efficient.
- The web version runs locally on your computer by default. Uploaded data is processed by the local Streamlit process; do not expose the app to a public network unless you configure appropriate security.
- Automatic suggestions flag potential issues; they do not silently modify data.
- IQR outliers may be legitimate business values. Review before removing or capping.
- Undo stores full in-memory copies and can use substantial RAM on large datasets.
- Excel export requires a supported Excel engine and may be slower for large files.
- Validation checks are practical basic rules, not proof that an email address or phone number is active.
- For CSV input, delimiter detection is not enabled in this release; comma-separated CSV is expected.
