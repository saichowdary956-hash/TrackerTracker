from __future__ import annotations

import os
import shutil
import tempfile
from pathlib import Path

from flask import Flask, request, send_file, render_template_string
from werkzeug.utils import secure_filename
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment

from datalog_csvsync import parse_csv, import_reports

app = Flask(__name__)

# Adjust these limits to match the size of your CSV files and your Render plan.
MAX_FILES = 50
MAX_REQUEST_MB = 100
MAX_FILE_MB = 10

app.config["MAX_CONTENT_LENGTH"] = MAX_REQUEST_MB * 1024 * 1024

BASE_DIR = Path(__file__).resolve().parent
SOURCE_WORKBOOK = BASE_DIR / "Daily_tracker.xlsx"

PAGE = """<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>RideTracker | CSV to Excel</title>
<style>
*{box-sizing:border-box}
body{margin:0;padding:24px;background:#f3f5f8;color:#172033;font-family:Arial,sans-serif}
main{max-width:760px;margin:36px auto}
.panel{background:#fff;border-radius:14px;padding:28px;box-shadow:0 5px 22px #15233b14}
h1{margin-top:0}
p{color:#586579;line-height:1.55}
input{display:block;width:100%;margin:22px 0}
button{border:0;border-radius:8px;padding:13px 20px;background:#175cd3;color:#fff;font-size:16px;cursor:pointer}
button:disabled{opacity:.6;cursor:wait}
.note{margin-top:22px;padding:13px;border-radius:8px;background:#fff8e6;color:#604b1d;font-size:13px;line-height:1.5}
#status{margin-top:16px;color:#175cd3;font-size:14px}
</style>
</head>
<body><main><section class="panel">
<h1>RideTracker</h1>
<p>Upload up to 50 Data Logger CSV files in one batch. Each valid, non-duplicate CSV creates one row in the Excel tracker.</p>
<form id="uploadForm" method="post" action="/process" enctype="multipart/form-data">
<label for="files"><strong>Select CSV files</strong></label>
<input id="files" type="file" name="files" accept=".csv,text/csv" multiple required>
<button id="submitBtn" type="submit">Process CSVs &amp; Download Excel</button>
<div id="status" aria-live="polite"></div>
</form>
<div class="note"><strong>Upload limits:</strong> Up to 50 files, 10 MB per file, and 100 MB total per request. Keep the downloaded workbook as your updated master copy. Render's local filesystem is temporary; this app does not permanently save uploaded CSVs or workbook changes between requests.</div>
</section></main>
<script>
const form=document.getElementById('uploadForm');
const input=document.getElementById('files');
const button=document.getElementById('submitBtn');
const status=document.getElementById('status');
input.addEventListener('change',()=>{
  const files=[...input.files];
  if(files.length>50){status.textContent='Please select no more than 50 CSV files.';input.value='';return;}
  const tooLarge=files.find(f=>f.size>10*1024*1024);
  status.textContent=tooLarge?`${tooLarge.name} exceeds the 10 MB per-file limit.`:`${files.length} file(s) selected.`;
});
form.addEventListener('submit',(e)=>{
  const files=[...input.files];
  if(files.length>50){e.preventDefault();status.textContent='Maximum 50 files per upload.';return;}
  if(files.some(f=>f.size>10*1024*1024)){e.preventDefault();status.textContent='One or more files exceed 10 MB.';return;}
  const total=files.reduce((n,f)=>n+f.size,0);
  if(total>100*1024*1024){e.preventDefault();status.textContent='Total upload exceeds 100 MB.';return;}
  button.disabled=true;button.textContent='Processing…';status.textContent='Please keep this page open while the workbook is generated.';
});
</script>
</body></html>"""


@app.get("/")
def home():
    return render_template_string(PAGE)


@app.get("/health")
def health():
    return {"status": "ok", "app": "RideTracker", "max_files": MAX_FILES}


@app.errorhandler(413)
def request_too_large(_error):
    return (
        f"Upload is too large. Maximum total request size is {MAX_REQUEST_MB} MB "
        f"and maximum file count is {MAX_FILES}.",
        413,
    )


@app.post("/process")
def process_csvs():
    uploads = [
        item for item in request.files.getlist("files")
        if item and item.filename and item.filename.lower().endswith(".csv")
    ]

    if not uploads:
        return "Please select at least one CSV file.", 400
    if len(uploads) > MAX_FILES:
        return f"Maximum {MAX_FILES} CSV files are allowed per upload.", 400
    if not SOURCE_WORKBOOK.is_file():
        return "Daily_tracker.xlsx is missing from the deployed repository.", 500

    work_dir = Path(tempfile.mkdtemp(prefix="ridetracker_"))
    try:
        workbook_copy = work_dir / "Daily_tracker.xlsx"
        shutil.copy2(SOURCE_WORKBOOK, workbook_copy)

        # Save uploads to disk, enforce per-file size, and parse each CSV once.
        reports = []
        results = []
        for index, uploaded in enumerate(uploads):
            safe_name = secure_filename(uploaded.filename) or f"upload_{index + 1}.csv"
            csv_path = work_dir / f"{index:03d}_{safe_name}"
            uploaded.save(csv_path)

            if csv_path.stat().st_size > MAX_FILE_MB * 1024 * 1024:
                results.append((safe_name, "FAILED", f"File exceeds {MAX_FILE_MB} MB."))
                csv_path.unlink(missing_ok=True)
                continue

            try:
                report = parse_csv(csv_path)
                report["source_file"] = safe_name
                reports.append(report)
                results.append((safe_name, "VALIDATED", "CSV structure recognized."))
            except Exception as exc:
                results.append((safe_name, "FAILED", f"{type(exc).__name__}: {exc}"))

        # Load the workbook once, check duplicates, import all valid files, save once.
        wb = load_workbook(workbook_copy)
        imported_results, final_results = import_reports(
            wb, reports, results, sheet_name="DailyTracker"
        )

        if imported_results == 0:
            lines = "<br>".join(
                f"{name}: {status} - {detail}"
                for name, status, detail in final_results
            )
            shutil.rmtree(work_dir, ignore_errors=True)
            return (
                f"<h2>No files were imported</h2><p>{lines}</p>"
                "<p><a href='/'>Back</a></p>",
                400,
            )

        # Replace the prior run's report sheet, then save the workbook once.
        if "Import Status" in wb.sheetnames:
            del wb["Import Status"]
        report_ws = wb.create_sheet("Import Status")
        report_ws.append(["File Name", "Status", "Details"])
        for name, status, detail in final_results:
            report_ws.append([name, status, detail])

        report_ws.freeze_panes = "A2"
        report_ws.auto_filter.ref = report_ws.dimensions
        for cell in report_ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="175CD3")
            cell.alignment = Alignment(horizontal="center")
        report_ws.column_dimensions["A"].width = 42
        report_ws.column_dimensions["B"].width = 16
        report_ws.column_dimensions["C"].width = 90
        for row in report_ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(vertical="top", wrap_text=True)

        output_path = work_dir / "RideTracker_Updated.xlsx"
        wb.save(output_path)
        wb.close()

        response = send_file(
            output_path,
            as_attachment=True,
            download_name="RideTracker_Updated.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        response.call_on_close(lambda: shutil.rmtree(work_dir, ignore_errors=True))
        return response

    except Exception as exc:
        shutil.rmtree(work_dir, ignore_errors=True)
        app.logger.exception("RideTracker batch processing failed")
        return (
            f"RideTracker could not complete this batch ({type(exc).__name__}). "
            "Check the Render service logs for the detailed error. "
            "No completed workbook was returned.",
            500,
        )


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", "10000")))
