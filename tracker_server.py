from __future__ import annotations

import shutil
import tempfile
import zipfile
from pathlib import Path

from flask import Flask, request, send_file, render_template_string
from werkzeug.utils import secure_filename

from openpyxl import load_workbook
from csv_data_importer import sync_many

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 250 * 1024 * 1024

BASE_DIR = Path(__file__).resolve().parent
TEMPLATE_CANDIDATES = [
    BASE_DIR / "daily_data_tracker_template.xlsx",
    BASE_DIR / "Daily_tracker.xlsx",
]
SOURCE_WORKBOOK = next((p for p in TEMPLATE_CANDIDATES if p.is_file()), None)

PAGE = """<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>DataTrackingtool CSV Import</title>
<style>
*{box-sizing:border-box}body{margin:0;min-height:100vh;padding:20px;background:#f4f6fa;color:#172033;font-family:Arial,sans-serif;display:flex;align-items:center;justify-content:center}
main{width:100%;max-width:480px}.panel{background:#fff;border:1px solid #e7ebf2;border-radius:18px;padding:32px 26px;box-shadow:0 12px 36px rgba(20,35,60,.08);text-align:center}
h1{font-size:25px;margin:0 0 12px}.hint{color:#586579;font-size:14px;line-height:1.5;margin:0 0 24px}
.upload{display:block;padding:20px;border:1.5px dashed #aebbd0;border-radius:10px;background:#f8faff;color:#24436e;font-weight:bold;cursor:pointer}
.upload input{display:none}button{width:100%;margin-top:18px;padding:15px;border:0;border-radius:10px;background:#175cd3;color:#fff;font-size:16px;font-weight:bold;cursor:pointer}
button:disabled{background:#8798b3;cursor:not-allowed}#status{margin-top:14px;font-size:13px;color:#586579;white-space:pre-wrap;overflow-wrap:anywhere}
</style></head>
<body><main><section class="panel">
<h1>DataTrackingtool</h1>
<form id="upload-form" method="post" action="/process" enctype="multipart/form-data">
<label class="upload" for="files"><span id="upload-label">＋ Select CSV files</span>
<input id="files" type="file" name="files" accept=".csv,text/csv" multiple required></label>
<button type="submit" id="submit-button">Process &amp; Download Excel</button>
</form><div id="status" role="status"></div>
</section></main>
<script>
const form=document.getElementById('upload-form');
const input=document.getElementById('files');
const label=document.getElementById('upload-label');
const button=document.getElementById('submit-button');
const statusBox=document.getElementById('status');
let busy=false;
input.addEventListener('change',()=>{
 const n=input.files.length;
 label.textContent=n===1?input.files[0].name:(n?`${n} CSV files selected`:'＋ Select CSV files');
 statusBox.textContent='';
});
form.addEventListener('submit',async e=>{
 e.preventDefault(); if(busy||!input.files.length)return;
 busy=true;button.disabled=true;button.textContent='Processing CSV files...';statusBox.textContent='Please wait...';
 try{
  const response=await fetch('/process',{method:'POST',body:new FormData(form)});
  const type=response.headers.get('content-type')||'';
  if(!response.ok){
   const message=type.includes('application/json')?(await response.json()).error:await response.text();
   throw new Error(message||`Server error (${response.status})`);
  }
  const blob=await response.blob();
  if(!blob.size)throw new Error('The server returned an empty Excel file.');
  const url=URL.createObjectURL(blob);
  const a=document.createElement('a');a.href=url;
  const now=new Date(),pad=n=>String(n).padStart(2,'0');
  a.download=`DataTrackingtool_${now.getFullYear()}-${pad(now.getMonth()+1)}-${pad(now.getDate())}_${pad(now.getHours())}-${pad(now.getMinutes())}-${pad(now.getSeconds())}.xlsx`;
  document.body.appendChild(a);a.click();a.remove();
  setTimeout(()=>URL.revokeObjectURL(url),30000);
  statusBox.textContent='Excel export created successfully.';
 }catch(err){statusBox.textContent='Import failed: '+err.message;}
 finally{busy=false;button.disabled=false;button.textContent='Process & Download Excel';input.value='';label.textContent='＋ Select CSV files';}
});
</script></body></html>"""

@app.get("/")
def home():
    return render_template_string(PAGE)

@app.get("/health")
def health():
    return {"status": "ok", "app": "DataTrackingtool CSV Import"}

@app.post("/process")
def process_csvs():
    uploads = [f for f in request.files.getlist("files") if f and f.filename]
    if not uploads:
        return {"error": "Select at least one CSV file."}, 400
    if SOURCE_WORKBOOK is None:
        return {"error": "Tracker template is missing. Keep DataTrackingtool_TwoSheet_Template.xlsx in the same folder as app.py."}, 500

    work_dir = Path(tempfile.mkdtemp(prefix="datatrackingtool_"))
    workbook_copy = work_dir / "DataTrackingtool_Output.xlsx"
    shutil.copy2(SOURCE_WORKBOOK, workbook_copy)

    csv_paths, failures = [], []
    try:
        for index, upload in enumerate(uploads, start=1):
            original_name = upload.filename or f"upload_{index}.csv"
            safe_name = secure_filename(original_name) or f"upload_{index}.csv"
            csv_path = work_dir / f"{index:04d}_{safe_name}"
            upload.save(csv_path)
            csv_paths.append(csv_path)

        try:
            summary = sync_many(csv_paths, workbook_copy)
        except Exception as exc:
            return {"error": f"Import failed: {type(exc).__name__}: {exc}"}, 400

        # Validate the completed XLSX package before returning it to the browser.
        if not zipfile.is_zipfile(workbook_copy):
            raise ValueError("Generated workbook is not a valid XLSX ZIP package.")
        with zipfile.ZipFile(workbook_copy, "r") as archive:
            bad_member = archive.testzip()
            required_parts = {"[Content_Types].xml", "xl/workbook.xml"}
            missing_parts = required_parts.difference(archive.namelist())
            if bad_member or missing_parts:
                raise ValueError(
                    f"Generated XLSX validation failed (bad member: {bad_member}, "
                    f"missing parts: {sorted(missing_parts)})."
                )
        wb = load_workbook(workbook_copy, read_only=True, data_only=False)
        required = {"Overall Tracker", "Day-to-Day Tracker"}
        missing = required.difference(wb.sheetnames)
        wb.close()
        if missing:
            raise ValueError("Template is missing required worksheets: " + ", ".join(sorted(missing)))

        response = send_file(
            workbook_copy,
            as_attachment=True,
            download_name="DataTrackingtool.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            max_age=0,
        )
        response.headers["Content-Type"] = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        response.headers["X-Content-Type-Options"] = "nosniff"
        response.headers["Cache-Control"] = "no-store"
        response.headers["X-Import-Summary"] = summary
        response.call_on_close(lambda: shutil.rmtree(work_dir, ignore_errors=True))
        return response
    except Exception as exc:
        shutil.rmtree(work_dir, ignore_errors=True)
        return {"error": f"{type(exc).__name__}: {exc}"}, 500

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(__import__("os").environ.get("PORT", "5000")), debug=False)
