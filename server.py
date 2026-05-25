"""
MedSort Web UI - Zero-Clutter interface.

Run:
    uvicorn server:app --reload --port 8000
Then open http://localhost:8000
"""

import os
import tempfile
from io import BytesIO
from pathlib import Path

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import HTMLResponse, Response

from main import build_docx, process_case

app = FastAPI(title="MedSort")


INDEX_HTML = """<!DOCTYPE html>
<html lang="he" dir="rtl">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1" />
<title>MedSort - טבלת סיכום מסמכים רפואיים</title>
<script src="https://cdn.tailwindcss.com"></script>
<link href="https://fonts.googleapis.com/css2?family=Heebo:wght@300;400;500;600;700&display=swap" rel="stylesheet">
<style>
  body { font-family: 'Heebo', system-ui, sans-serif; }
  .spinner { border: 3px solid #e2e8f0; border-top-color: #0ea5e9; border-radius: 50%; animation: spin 0.8s linear infinite; }
  @keyframes spin { to { transform: rotate(360deg); } }
</style>
</head>
<body class="bg-slate-50 min-h-screen flex items-center justify-center px-4">

<div class="w-full max-w-2xl">

  <div class="text-center mb-8">
    <h1 class="text-3xl font-bold text-slate-900">MedSort</h1>
    <p class="text-slate-500 mt-1">טבלת סיכום מסמכים רפואיים — חוות דעת ביטוח לאומי</p>
  </div>

  <!-- Upload state -->
  <div id="upload-state" class="bg-white rounded-2xl shadow-sm border border-slate-200 p-8">

    <div id="drop-zone" class="border-2 border-dashed border-slate-300 rounded-xl p-10 text-center cursor-pointer hover:border-sky-400 hover:bg-sky-50/50 transition">
      <div class="text-5xl mb-3">📄</div>
      <div class="text-slate-700 font-medium text-lg">גרור לכאן את מסמכי המטופל</div>
      <div class="text-slate-400 text-sm mt-1">PDFs, סריקות, צילומים · ניתן להעלות מספר קבצים</div>
      <input id="file-input" type="file" accept=".pdf,.jpg,.jpeg,.png,.webp" multiple class="hidden" />
    </div>

    <div id="file-list" class="mt-4 space-y-2 hidden"></div>

    <div class="mt-6">
      <label class="block text-sm font-medium text-slate-700 mb-2">הקשר התיק</label>
      <textarea id="context" rows="2" placeholder="לדוגמה: פגיעה אורתופדית בברכיים מתאונת דרכים 04/2024 — תביעה לביטוח לאומי" class="w-full border border-slate-300 rounded-lg px-4 py-3 text-slate-900 placeholder:text-slate-400 focus:border-sky-400 focus:ring-2 focus:ring-sky-100 focus:outline-none resize-none"></textarea>
    </div>

    <button id="submit-btn" class="mt-6 w-full bg-sky-600 hover:bg-sky-700 disabled:bg-slate-300 disabled:cursor-not-allowed text-white font-medium py-3 rounded-lg transition" disabled>
      צור טבלה
    </button>

    <div id="error-box" class="mt-4 hidden bg-red-50 border border-red-200 text-red-700 rounded-lg p-3 text-sm"></div>
  </div>

  <!-- Processing state -->
  <div id="processing-state" class="hidden bg-white rounded-2xl shadow-sm border border-slate-200 p-12 text-center">
    <div class="spinner w-12 h-12 mx-auto mb-6"></div>
    <h2 class="text-xl font-semibold text-slate-900">מעבד את המסמכים</h2>
    <p class="text-slate-500 mt-2">ה-AI קורא, מסנן ומסכם. זה לוקח עד דקה.</p>
  </div>

  <!-- Done state -->
  <div id="done-state" class="hidden bg-white rounded-2xl shadow-sm border border-slate-200 p-10 text-center">
    <div class="text-5xl mb-4">✓</div>
    <h2 class="text-xl font-semibold text-slate-900 mb-6">הטבלה מוכנה</h2>
    <a id="download-link" href="#" download="טבלת_סיכום.docx" class="inline-block bg-sky-600 hover:bg-sky-700 text-white font-medium px-8 py-3 rounded-lg transition">
      הורד טבלה (Word)
    </a>
    <button id="reset-btn" class="block mx-auto mt-4 text-sm text-slate-500 hover:text-slate-700">
      תיק חדש
    </button>
  </div>

</div>

<script>
const fileInput = document.getElementById('file-input');
const dropZone = document.getElementById('drop-zone');
const fileList = document.getElementById('file-list');
const submitBtn = document.getElementById('submit-btn');
const contextEl = document.getElementById('context');
const errorBox = document.getElementById('error-box');
const uploadState = document.getElementById('upload-state');
const processingState = document.getElementById('processing-state');
const doneState = document.getElementById('done-state');
const downloadLink = document.getElementById('download-link');
const resetBtn = document.getElementById('reset-btn');

let files = [];
let downloadUrl = null;

function refreshUI() {
  if (files.length === 0) {
    fileList.classList.add('hidden');
    submitBtn.disabled = true;
    return;
  }
  fileList.classList.remove('hidden');
  fileList.innerHTML = files.map((f, i) => `
    <div class="flex items-center justify-between bg-slate-50 rounded-lg px-4 py-2 text-sm">
      <div class="flex items-center gap-2 text-slate-700">
        <span>📎</span>
        <span class="truncate">${f.name}</span>
        <span class="text-slate-400 text-xs">(${(f.size/1024).toFixed(0)} KB)</span>
      </div>
      <button onclick="removeFile(${i})" class="text-slate-400 hover:text-red-500 text-lg">×</button>
    </div>
  `).join('');
  submitBtn.disabled = false;
}

function removeFile(i) {
  files.splice(i, 1);
  refreshUI();
}
window.removeFile = removeFile;

dropZone.addEventListener('click', () => fileInput.click());
fileInput.addEventListener('change', (e) => { addFiles(e.target.files); });

['dragenter','dragover'].forEach(ev => {
  dropZone.addEventListener(ev, (e) => { e.preventDefault(); dropZone.classList.add('border-sky-400','bg-sky-50/50'); });
});
['dragleave','drop'].forEach(ev => {
  dropZone.addEventListener(ev, (e) => { e.preventDefault(); dropZone.classList.remove('border-sky-400','bg-sky-50/50'); });
});
dropZone.addEventListener('drop', (e) => { addFiles(e.dataTransfer.files); });

function addFiles(fileList) {
  for (const f of fileList) {
    const ext = f.name.toLowerCase().split('.').pop();
    if (['pdf','jpg','jpeg','png','webp'].includes(ext)) {
      files.push(f);
    }
  }
  refreshUI();
}

submitBtn.addEventListener('click', async () => {
  if (files.length === 0) return;
  if (!contextEl.value.trim()) {
    showError('יש להזין הקשר תיק');
    return;
  }
  errorBox.classList.add('hidden');

  uploadState.classList.add('hidden');
  processingState.classList.remove('hidden');

  const formData = new FormData();
  formData.append('context', contextEl.value.trim());
  files.forEach(f => formData.append('files', f));

  try {
    const res = await fetch('/process', { method: 'POST', body: formData });
    if (!res.ok) {
      const errText = await res.text();
      throw new Error(errText || 'שגיאה בעיבוד');
    }
    const blob = await res.blob();
    downloadUrl = URL.createObjectURL(blob);
    downloadLink.href = downloadUrl;
    processingState.classList.add('hidden');
    doneState.classList.remove('hidden');
  } catch (err) {
    processingState.classList.add('hidden');
    uploadState.classList.remove('hidden');
    showError(err.message);
  }
});

resetBtn.addEventListener('click', () => {
  if (downloadUrl) URL.revokeObjectURL(downloadUrl);
  downloadUrl = null;
  files = [];
  contextEl.value = '';
  refreshUI();
  doneState.classList.add('hidden');
  uploadState.classList.remove('hidden');
});

function showError(msg) {
  errorBox.textContent = msg;
  errorBox.classList.remove('hidden');
}
</script>
</body>
</html>
"""


@app.get("/", response_class=HTMLResponse)
async def index():
    return INDEX_HTML


@app.post("/process")
async def process(
    context: str = Form(...),
    files: list[UploadFile] = File(...),
):
    if not context.strip():
        raise HTTPException(status_code=400, detail="הקשר תיק לא הוזן")
    if not files:
        raise HTTPException(status_code=400, detail="לא הועלו קבצים")
    if not os.environ.get("ANTHROPIC_API_KEY"):
        raise HTTPException(
            status_code=500, detail="ANTHROPIC_API_KEY לא מוגדר בשרת"
        )

    # Save uploads to a temp dir; clean up at end (Zero Data Retention)
    with tempfile.TemporaryDirectory() as tmp:
        tmp_path = Path(tmp)
        paths = []
        for f in files:
            ext = Path(f.filename).suffix.lower()
            if ext not in {".pdf", ".jpg", ".jpeg", ".png", ".webp", ".gif"}:
                raise HTTPException(
                    status_code=400, detail=f"סוג קובץ לא נתמך: {f.filename}"
                )
            target = tmp_path / f.filename
            target.write_bytes(await f.read())
            paths.append(target)

        try:
            data = process_case(context, paths)
        except Exception as e:
            raise HTTPException(status_code=500, detail=f"שגיאה בעיבוד AI: {e}")

        # Build the docx into an in-memory buffer
        buf = BytesIO()
        build_docx(data, buf)
        buf.seek(0)
        docx_bytes = buf.read()

    # Temp dir auto-deleted by context manager exit
    return Response(
        content=docx_bytes,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={
            "Content-Disposition": 'attachment; filename="medsort_table.docx"',
        },
    )
