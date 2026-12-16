# CSV to XLSX

A small Flask web app for converting CSV files to Excel workbooks without damaging long numeric identifiers. Files up to **50 MB** are supported, and uploads are treated as temporary.

Built for [PythonAnywhere](https://www.pythonanywhere.com/), but runs anywhere Flask runs.

## What it does

- Streams the CSV into an XLSX workbook one row at a time instead of loading the whole file into memory.
- Uses XlsxWriter in `constant_memory` mode for low memory use and fast XML generation.
- Writes numeric-looking values with **more than 15 digits** as text cells, so Excel keeps every digit and does not switch to scientific notation.
- Keeps leading zeros, leading plus signs, and exponent notation (`1e5`) as text so the original representation is preserved.
- Leaves ordinary integers and decimals as numeric Excel cells.
- Stores formula-looking text such as `=1+1` as a literal string, not as a formula.
- Splits data across multiple worksheets when a file exceeds Excel's `1,048,576` row limit. The header row is repeated on each sheet when "First row is a header" is enabled.
- Detects UTF-8 (with or without BOM), UTF-16/UTF-32 with BOM, and falls back to Windows-1252. Autodetects comma, semicolon, tab, and pipe delimiters.
- Deletes the uploaded CSV immediately after conversion and deletes the generated XLSX as soon as the download response closes.

## Project layout

```text
.
├── app.py                # Flask routes, upload limits, temporary file cleanup
├── converter.py          # Streaming CSV -> XLSX conversion logic
├── wsgi.py               # Optional WSGI entry point
├── templates/
│   └── index.html        # Upload/download interface
├── static/
│   ├── app.js            # Upload progress, download handling, validation
│   └── style.css         # Responsive UI styles
├── tests/
│   ├── test_app.py
│   └── test_converter.py
├── requirements.txt
├── requirements-dev.txt
└── pytest.ini
```

## Run locally

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements-dev.txt
python app.py
```

Open <http://127.0.0.1:5000>.

Run the tests with:

```powershell
python -m pytest
```

## Deploy on PythonAnywhere

The steps below use a virtualenv and a manually configured web app, which is the recommended approach for an existing Flask project.

### 1. Put the code on PythonAnywhere

Upload the project (Git clone, the Files tab, or an archive) so it lives at a path like:

```text
/home/YOUR_USERNAME/CSVtoXLSX
```

### 2. Create the virtualenv and install dependencies

Open a Bash console on PythonAnywhere:

```bash
cd ~/CSVtoXLSX
mkvirtualenv --python=/usr/bin/python3.13 csv2xlsx
pip install -r requirements.txt
```

Use the Python version that matches the web app you choose in the next step. PythonAnywhere's Flask guide uses `/usr/bin/python3.13` in its examples; choose any supported Python 3 version available in your account.

### 3. Create the web app

1. Go to the **Web** tab and click **Add a new web app**.
2. Choose **Manual configuration**.
3. Choose the same Python version used for the virtualenv.
4. In the **Virtualenv** section, enter `csv2xlsx` (or the full path shown after entering the name).

### 4. Configure the WSGI file

Click the WSGI configuration file link on the Web tab and replace the Flask section with:

```python
import sys

path = "/home/YOUR_USERNAME/CSVtoXLSX"
if path not in sys.path:
    sys.path.insert(0, path)

from app import app as application
```

For this project, **do not** add `app.run()` to the WSGI file. `app.py` already guards `app.run()` behind `if __name__ == "__main__":`, so importing `app` is safe.

If you want to override the temporary directory, set it before importing the app:

```python
import os

os.environ.setdefault("CSV2XLSX_TEMP_DIR", "/tmp/csv2xlsx")
```

The default is already a `csv2xlsx` directory inside the system temporary directory.

### 5. Reload and test

Click **Reload** on the Web tab, then open:

```text
https://YOUR_USERNAME.pythonanywhere.com
```

The health check endpoint is available at `/healthz`.

## Configuration

Environment variables are read when `app.py` is imported:

| Variable                     | Default                  | Purpose                                                               |
| ---------------------------- | ------------------------ | --------------------------------------------------------------------- |
| `CSV2XLSX_MAX_UPLOAD_BYTES`  | `52428800` (50 MB)       | Maximum accepted CSV size. The UI and server limit update together.   |
| `CSV2XLSX_TEMP_DIR`          | `<system temp>/csv2xlsx` | Root directory for per-request job folders.                           |
| `CSV2XLSX_STALE_JOB_SECONDS` | `21600` (6 hours)        | Abandoned job folders older than this are removed on the next upload. |
| `PORT`                       | `5000`                   | Local development server port only.                                   |

`MAX_CONTENT_LENGTH` adds 2 MB of multipart overhead to the upload limit; the exact file size is checked while copying the upload stream.

## Important PythonAnywhere limits

- **CPU allowance:** free accounts currently include **100 CPU-seconds per day**; paid Developer accounts include 5,000 CPU-seconds per day. A 50 MB conversion can exceed the free daily allowance.
- **Workers:** a request occupies one web worker while converting. On a single-worker account, concurrent uploads wait in line.
- **Filesystem speed:** PythonAnywhere's network filesystem is slower than local disk, so expect conversions and downloads to take longer than local benchmarks.
- **Long requests:** very large conversions may run into platform request limits. For a site that regularly converts files close to 50 MB, use a paid plan with more CPU/workers and consider moving conversion into an async task queue or always-on worker.
- For reference, a synthetic 26 MB / 200,000-row / 1.6-million-cell CSV converted in about 22 seconds on the development machine used to build this project.

A single web request is used here deliberately so there is no queue database, job storage, or persistent state. Every request is independent.

## Security notes

- This app has no authentication. If the site is public, enable password protection on PythonAnywhere or add authentication before exposing the upload endpoint.
- The uploaded file is written to a unique temporary directory, and the generated workbook is deleted after the response closes. Stale directories are cleaned up on later uploads.
- CSV field contents are written as strings; formula-looking values are never stored as Excel formulas.
- Values exceeding Excel's `32,767` character cell limit (UTF-16 units) are rejected with a clear error instead of being silently truncated.

## Using the converter directly

```python
from converter import convert_csv_to_xlsx

stats = convert_csv_to_xlsx("input.csv", "output.xlsx")
print(stats)
# ConversionStats(data_rows=..., sheets=..., cells_written=..., long_numbers_preserved=...)
```

Useful converter options:

```python
convert_csv_to_xlsx(
    "input.csv",
    "output.xlsx",
    max_rows_per_sheet=1_048_576,
    first_row_as_header=True,
)
```
