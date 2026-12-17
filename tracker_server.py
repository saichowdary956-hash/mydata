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
<meta name="theme-color" content="#fffaf4">
<title>DataTrackingtool CSV Import</title>
<style>
:root{
 --navy:#082b78;
 --saffron:#ff7900;
 --green:#16a51b;
 --ink:#172033;
 --muted:#64748b;
 --line:#dce5f4;
}
*{box-sizing:border-box}
html{min-height:100%;background:#fff}
body{
 margin:0;min-height:100vh;padding:24px;
 background:radial-gradient(ellipse at 12% 8%,rgba(255,145,35,.07),transparent 34%),
            radial-gradient(ellipse at 88% 92%,rgba(31,177,45,.07),transparent 34%),#fbfcff;
 color:var(--ink);font-family:Arial,Helvetica,sans-serif;
 display:flex;align-items:center;justify-content:center;
}
main{width:100%;max-width:680px}
.panel{
 position:relative;text-align:center;padding:clamp(28px,6vw,54px) clamp(20px,5vw,42px);
 border:3px solid transparent;border-radius:30px;
 background:linear-gradient(#fff,#fff) padding-box,
            linear-gradient(115deg,var(--saffron) 0%,#ffad16 42%,#a6c51b 68%,#21b832 100%) border-box;
 box-shadow:0 18px 48px rgba(16,42,90,.10),0 8px 22px rgba(255,126,0,.05);
}
h1{color:var(--navy);font-size:clamp(28px,5.5vw,42px);line-height:1.15;letter-spacing:-1.1px;margin:0 0 clamp(30px,6vw,48px);font-weight:750}
form{width:100%}
.upload{
 min-height:132px;width:100%;display:flex;align-items:center;justify-content:center;gap:18px;
 padding:22px 18px;border:2px dashed #123b91;border-radius:22px;
 background:linear-gradient(110deg,#fff 0%,#f8faff 52%,#fff 100%);
 color:var(--navy);font-size:clamp(19px,3.8vw,27px);font-weight:700;
 cursor:pointer;transition:border-color .18s ease,background .18s ease,transform .18s ease;
}
.upload:hover{border-color:var(--saffron);background:#fffaf4}
.upload:active{transform:scale(.995)}
.upload-icon{width:54px;height:54px;flex:0 0 auto;color:var(--saffron)}
#upload-label{min-width:0;overflow-wrap:anywhere}
.upload input{display:none}
button{
 width:100%;min-height:78px;margin-top:24px;padding:18px 20px;border:0;border-radius:20px;
 background:linear-gradient(105deg,#ff7900 0%,#ed8500 30%,#59a90b 66%,#079b19 100%);
 color:#fff;font-size:clamp(17px,3.5vw,25px);font-weight:750;letter-spacing:-.25px;
 cursor:pointer;box-shadow:0 12px 22px rgba(31,151,39,.17),0 7px 15px rgba(255,121,0,.13);
 display:flex;align-items:center;justify-content:center;gap:14px;
 transition:filter .18s ease,transform .18s ease,box-shadow .18s ease;
}
button:hover{filter:saturate(1.08) brightness(1.02);box-shadow:0 14px 26px rgba(31,151,39,.22),0 8px 18px rgba(255,121,0,.17)}
button:active{transform:translateY(1px)}
button:disabled{background:linear-gradient(105deg,#a8a8a8,#8c9a8b);box-shadow:none;cursor:not-allowed}
.download-icon{width:30px;height:30px;flex:0 0 auto}
#status{margin-top:18px;font-size:14px;line-height:1.5;color:var(--muted);white-space:pre-wrap;overflow-wrap:anywhere;min-height:0}
@media(max-width:520px){
 body{padding:18px;}
 .panel{border-radius:25px;padding:34px 20px 30px;}
 h1{margin-bottom:30px;letter-spacing:-.8px;}
 .upload{min-height:112px;gap:12px;border-radius:18px;padding:18px 12px;}
 .upload-icon{width:44px;height:44px;}
 button{min-height:68px;margin-top:20px;border-radius:17px;padding:15px 12px;gap:10px;}
 .download-icon{width:25px;height:25px;}
}
@media(prefers-reduced-motion:reduce){*,*::before,*::after{transition:none!important}}
</style></head>
<body><main><section class="panel">
<h1>DataTrackingtool</h1>
<form id="upload-form" method="post" action="/process" enctype="multipart/form-data">
<label class="upload" for="files">
<svg class="upload-icon" viewBox="0 0 64 64" fill="none" aria-hidden="true"><path d="M18 46H14.5C7.6 46 2 40.4 2 33.5S7.6 21 14.5 21c1.1 0 2.2.15 3.2.42C21 12.7 29.5 7 39.2 7 52 7 62 17.1 62 29.5c0 9.1-5.4 16.8-13.2 20.1" stroke="currentColor" stroke-width="5.5" stroke-linecap="round" stroke-linejoin="round"/><path d="M32 58V29m0 0L21 40m11-11 11 11" stroke="currentColor" stroke-width="5.5" stroke-linecap="round" stroke-linejoin="round"/></svg>
<span id="upload-label">＋ Select CSV files</span>
<input id="files" type="file" name="files" accept=".csv,text/csv" multiple required>
</label>
<button type="submit" id="submit-button"><svg class="download-icon" viewBox="0 0 32 32" fill="none" aria-hidden="true"><path d="M16 3v17m0 0 7-7m-7 7-7-7M4 23v5h24v-5" stroke="currentColor" stroke-width="3" stroke-linecap="round" stroke-linejoin="round"/></svg><span>Process &amp; Download Excel</span></button>
</form><div id="status" role="status" aria-live="polite"></div>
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
 busy=true;button.disabled=true;button.querySelector('span').textContent='Processing CSV files...';statusBox.textContent='Please wait...';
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
 finally{busy=false;button.disabled=false;button.querySelector('span').textContent='Process & Download Excel';input.value='';label.textContent='＋ Select CSV files';}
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
