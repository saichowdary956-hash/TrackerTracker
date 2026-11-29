# RideTracker – improved CSV-to-Excel batch importer

## Included files
- `app.py` – Flask upload interface and batch endpoint
- `datalog_csvsync.py` – CSV parsing, duplicate detection and workbook row import
- `requirements.txt` – Python dependencies
- `render.yaml` – suggested Render deployment configuration

Keep your existing `Daily_tracker.xlsx` in the same repository folder as `app.py`.

## Improvements
- Up to 50 CSV files in one request
- 10 MB per CSV and 100 MB total request limit (adjust in `app.py` if your Render plan and file sizes require it)
- Each CSV is parsed once
- Excel workbook is loaded once and saved once per upload batch
- Duplicate Drive IDs are skipped, both against the existing workbook and within the current batch
- A failed CSV is reported without preventing other valid CSVs from importing
- Import Status worksheet lists imported, failed and skipped files
- Existing workbook is copied to a temporary working folder; the repository template is not modified
- `/health` endpoint for Render health checks

## Deploy on Render
1. Commit `app.py`, `datalog_csvsync.py`, `requirements.txt`, `render.yaml`, and your existing `Daily_tracker.xlsx` to the same directory in your GitHub repository.
2. In Render, use the repository containing these files.
3. Set the root directory if these files are in a subfolder.
4. Use the start command:
   `gunicorn app:app --workers 1 --threads 4 --timeout 300`
5. Deploy and test `/health`.

## Important operational notes
- The workbook template is the starting workbook on every request. Render's local filesystem is temporary, so this app does not retain edits from one upload request to the next. Download the output and use it as the next master template if you need cumulative records, or connect persistent storage/database in a later upgrade.
- The 100 MB limit applies to the complete HTTP request, not each file. The browser checks 50 files, 10 MB each, and 100 MB total; the server enforces the total request size and per-file size.
- A missing Drive ID cannot be used for duplicate detection.
- Verify the exact Excel header names in `Daily_tracker.xlsx`. The importer supports the header aliases listed in `META_TO_EXCEL`.
- Test with copies of real CSV files and compare a few known rows and durations before using the output operationally.
- If Render still returns 500, inspect the service logs. A batch endpoint cannot guarantee zero errors when the service runs out of memory, the request exceeds platform limits, or the workbook template is invalid.


## Local testing on Windows
1. Extract this ZIP into a NEW folder, separate from your production repository.
2. Copy a TEST COPY of your real `Daily_tracker.xlsx` into this folder. The workbook was not included because it was not supplied in the source-code message.
3. Double-click `START_LOCAL.bat`.
4. Open http://127.0.0.1:5000
5. Upload a small batch first, then test 10, 25 and 50 CSVs.
6. The local app uses the workbook in this test folder as its starting template. It does not modify your production repository.

## Local testing on macOS/Linux
```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
# Copy a TEST COPY of Daily_tracker.xlsx into this folder first.
flask --app app run --host 127.0.0.1 --port 5000
```

## GitHub isolation
Create a brand-new empty GitHub repository for testing and upload only the files in this folder plus your test copy of `Daily_tracker.xlsx`. Do not connect this test repository to your existing Render production service.
