import os
import shutil
import sys
import uuid
import threading
import subprocess
from datetime import datetime
from pathlib import Path
from typing import Dict, Any, List

from fastapi import FastAPI, HTTPException, UploadFile, File
from fastapi.responses import HTMLResponse, FileResponse, JSONResponse
from pydantic import BaseModel


APP_TITLE = "Pricer UI | Terminal Access"

PROJECT_ROOT = Path(__file__).resolve().parent.parent
PIPELINE_SCRIPT = PROJECT_ROOT / "run_all_chain.py"
UPLOAD_DIR = PROJECT_ROOT / "parsers" / "in"

RESULT_FILE = "Price_List_Interactive.xlsx"
ALLOWED_DOWNLOADS = {RESULT_FILE}


app = FastAPI(title=APP_TITLE)

_jobs: Dict[str, Dict[str, Any]] = {}
_jobs_lock = threading.Lock()
_pipeline_lock = threading.Lock()

REQUIRED_UPLOAD_FILES: List[str] = [
    "Анком.xls",
    "АРГО Бакалея.xls",
    "АРГО заморозка.xls",
    "АРГО ФРОВ.xls",
    "Продстар.xlsx",
    "ТД ТРИО.xlsx",
    "Юпитер Холл.xlsx",
]


class RunRequest(BaseModel):
    percent: float = 0.0


def _safe_relpath(p: Path) -> str:
    try:
        return str(p.relative_to(PROJECT_ROOT)).replace("\\", "/")
    except Exception:
        return ""


def _collect_outputs() -> List[str]:
    results: List[str] = []
    for rel in sorted(ALLOWED_DOWNLOADS):
        p = PROJECT_ROOT / rel
        if p.exists():
            results.append(rel)
    return results


def _collect_upload_status() -> Dict[str, Any]:
    present: List[str] = []
    missing: List[str] = []
    for name in REQUIRED_UPLOAD_FILES:
        p = UPLOAD_DIR / name
        if p.exists():
            present.append(name)
        else:
            missing.append(name)
    return {
        "required": list(REQUIRED_UPLOAD_FILES),
        "present": present,
        "missing": missing,
        "all_ready": len(missing) == 0,
    }


def _run_pipeline(job_id: str, price_adjust_percent: float) -> None:
    with _jobs_lock:
        _jobs[job_id]["status"] = "running"
        _jobs[job_id]["logs"] = ""
        _jobs[job_id]["result_files"] = []
        _jobs[job_id]["error"] = None

    cmd = [sys.executable, str(PIPELINE_SCRIPT)]
    env = os.environ.copy()
    env["PRICE_ADJUST_PERCENT"] = str(price_adjust_percent)

    try:
        with _pipeline_lock:
            proc = subprocess.run(
                cmd,
                cwd=str(PROJECT_ROOT),
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True,
                encoding="utf-8",
                errors="replace",
                env=env,
            )

        logs = proc.stdout or ""
        result_files = _collect_outputs()

        with _jobs_lock:
            _jobs[job_id]["logs"] = logs
            if proc.returncode == 0:
                _jobs[job_id]["status"] = "done"
                _jobs[job_id]["result_files"] = result_files
            else:
                _jobs[job_id]["status"] = "error"
                _jobs[job_id]["result_files"] = result_files
                _jobs[job_id]["error"] = (
                    f"Pipeline failed with exit code {proc.returncode}"
                )

    except Exception as e:
        with _jobs_lock:
            _jobs[job_id]["status"] = "error"
            _jobs[job_id]["error"] = str(e)


@app.get("/", response_class=HTMLResponse)
def home() -> HTMLResponse:
    html = """
<!DOCTYPE html>
<html lang="ru">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>ТД АЛЬЯНС | ETL SYSTEM</title>
    <link rel="preconnect" href="https://fonts.googleapis.com">
    <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
    <link href="https://fonts.googleapis.com/css2?family=JetBrains+Mono:wght@300;500;800&family=Unbounded:wght@400;700&display=swap" rel="stylesheet">
    <style>
        :root {
            --bg: #050505;
            --accent: #00f3ff;
            --accent-dim: rgba(0, 243, 255, 0.3);
            --text: #e0e0e0;
            --panel: rgba(0, 20, 20, 0.8);
            --border: rgba(0, 243, 255, 0.2);
            --error: #ff3e3e;
            --success: #00ff95;
        }

        * { margin: 0; padding: 0; box-sizing: border-box; }
        body {
            background-color: var(--bg);
            color: var(--text);
            font-family: 'JetBrains Mono', monospace;
            overflow-x: hidden;
            line-height: 1.5;
        }

        /* Фоновые эффекты */
        #matrix { position: fixed; top: 0; left: 0; z-index: -1; opacity: 0.15; }
        body::before {
            content: " ";
            position: fixed;
            top: 0; left: 0; bottom: 0; right: 0;
            background: linear-gradient(rgba(18, 16, 16, 0) 50%, rgba(0, 0, 0, 0.25) 50%), 
                        linear-gradient(90deg, rgba(255, 0, 0, 0.05), rgba(0, 255, 0, 0.02), rgba(0, 0, 255, 0.05));
            z-index: 1000;
            background-size: 100% 2px, 3px 100%;
            pointer-events: none;
        }

        .container { max-width: 1000px; margin: 0 auto; padding: 40px 20px; }

        header { margin-bottom: 60px; }
        .system-status { color: var(--accent); font-size: 0.8rem; letter-spacing: 2px; margin-bottom: 10px; }
        h1 { font-family: 'Unbounded', sans-serif; font-size: 3rem; text-transform: uppercase; color: #fff; }
        .subtitle { color: #888; border-left: 2px solid var(--accent); padding-left: 15px; margin-top: 10px; }

        /* Карточки-ноды */
        .card {
            background: var(--panel);
            border: 1px solid var(--border);
            padding: 30px;
            margin-bottom: 30px;
            position: relative;
            transition: 0.3s;
        }
        .card:hover { border-color: var(--accent); box-shadow: 0 0 20px var(--accent-dim); }
        .step-label { color: var(--accent); font-size: 0.7rem; font-weight: 800; text-transform: uppercase; margin-bottom: 15px; display: block; }
        .card-title { font-family: 'Unbounded', sans-serif; font-size: 1.2rem; margin-bottom: 20px; color: #fff; }

        /* Upload area */
        .dropzone {
            border: 1px dashed var(--border);
            padding: 40px;
            text-align: center;
            cursor: pointer;
            transition: 0.2s;
            background: rgba(0,0,0,0.3);
        }
        .dropzone.dragover { background: var(--accent-dim); border-color: var(--accent); }
        .dropzone-text { font-size: 1.1rem; color: var(--accent); font-weight: bold; }
        .hint { font-size: 0.8rem; color: #666; margin-top: 10px; }

        /* File List */
        .readyList {
            margin-top: 20px;
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(200px, 1fr));
            gap: 10px;
            font-size: 0.85rem;
        }
        .file-item { padding: 5px 10px; border: 1px solid rgba(255,255,255,0.05); }
        .file-item.ok { color: var(--success); border-color: rgba(0, 255, 149, 0.2); }
        .file-item.missing { color: #555; }

        /* Percent Control */
        .pct-controls {
            display: flex;
            align-items: center;
            gap: 20px;
            max-width: 400px;
        }
        .pct-btn {
            width: 50px; height: 50px;
            border: 1px solid var(--accent);
            background: transparent;
            color: var(--accent);
            font-size: 1.5rem;
            cursor: pointer;
            transition: 0.2s;
        }
        .pct-btn:hover { background: var(--accent); color: #000; }
        input[type="number"] {
            flex-grow: 1;
            background: rgba(0,0,0,0.5);
            border: 1px solid var(--border);
            color: #fff;
            font-family: 'JetBrains Mono';
            font-size: 1.5rem;
            text-align: center;
            padding: 10px;
        }

        /* Progress Bar */
        .progress-wrap { margin-top: 20px; }
        .progress-outer { height: 4px; background: rgba(255,255,255,0.1); width: 100%; position: relative; overflow: hidden; }
        .progress-bar { height: 100%; background: var(--accent); width: 0%; transition: width 0.3s; box-shadow: 0 0 10px var(--accent); }
        .progress-text { font-size: 0.7rem; color: #888; margin-top: 5px; text-transform: uppercase; }

        /* Run Button */
        .run-btn {
            width: 100%;
            padding: 20px;
            background: transparent;
            border: 1px solid var(--accent);
            color: var(--accent);
            font-family: 'Unbounded';
            font-size: 1rem;
            cursor: pointer;
            transition: 0.3s;
            text-transform: uppercase;
        }
        .run-btn:not(:disabled):hover { background: var(--accent); color: #000; box-shadow: 0 0 30px var(--accent); }
        .run-btn:disabled { opacity: 0.3; cursor: not-allowed; filter: grayscale(1); }

        /* Download Area */
        .download-zone {
            display: none;
            text-align: center;
            padding: 20px;
            border: 1px solid var(--success);
            background: rgba(0, 255, 149, 0.05);
            animation: pulse 2s infinite;
        }
        @keyframes pulse {
            0% { box-shadow: 0 0 0px rgba(0, 255, 149, 0); }
            50% { box-shadow: 0 0 20px rgba(0, 255, 149, 0.2); }
            100% { box-shadow: 0 0 0px rgba(0, 255, 149, 0); }
        }
        .download-link {
            color: var(--success);
            text-decoration: none;
            font-weight: bold;
            font-size: 1.2rem;
            display: block;
        }

        .error-msg { color: var(--error); font-size: 0.8rem; margin-top: 10px; }
    </style>
</head>
<body>
    <canvas id="matrix"></canvas>

    <div class="container">
        <header>
            <div class="system-status">>> SYSTEM: ONLINE // PROJECT: ETL_ALIANZ</div>
            <h1 id="main-title"></h1>
            <div class="subtitle" id="sub-title"></div>
        </header>

        <!-- Step 1: Upload -->
        <section class="card">
            <span class="step-label">Module 01</span>
            <h2 class="card-title">Загрузка источников (Excel)</h2>
            <div id="dropZone" class="dropzone">
                <div class="dropzone-text">ЗАГРУЗИТЕ ПРАЙС ЛИСТЫ</div>
                <div class="hint">Перетащите файлы .xls/.xlsx или кликните здесь</div>
                <input id="fileInput" type="file" multiple hidden accept=".xls,.xlsx" />
            </div>
            <div id="uploadError" class="error-msg"></div>
            
            <div class="progress-wrap" id="uploadProgressWrap" style="display:none;">
                <div class="progress-outer"><div id="uploadProgressBar" class="progress-bar"></div></div>
                <div id="uploadProgressText" class="progress-text">UPLOAD: 0%</div>
            </div>

            <div id="readyText" class="readyList">
                <!-- Сюда JS вставит список файлов -->
            </div>
        </section>

        <!-- Step 2: Price -->
        <section class="card">
            <span class="step-label">Module 02</span>
            <h2 class="card-title">Коррекция прайс-листа (%)</h2>
            <div class="pct-controls">
                <button class="pct-btn" id="minusBtn">-</button>
                <input id="percentInput" type="number" step="0.5" value="0" />
                <button class="pct-btn" id="plusBtn">+</button>
            </div>
            <div class="hint">Укажите наценку, которая будет применена ко всем позициям.</div>
        </section>

        <!-- Step 3: Execution -->
        <section class="card">
            <span class="step-label">Module 03</span>
            <h2 class="card-title">Процессинг данных</h2>
            <button id="runBtn" class="run-btn" disabled>СФОРМИРОВАТЬ КАТАЛОГ</button>
            
            <div class="progress-wrap">
                <div class="progress-outer"><div id="jobProgressBar" class="progress-bar"></div></div>
                <div id="jobProgressText" class="progress-text">STATUS: IDLE</div>
            </div>
            <div id="statusText" class="progress-text" style="margin-top:10px; color:var(--accent);"></div>
        </section>

        <!-- Step 4: Output -->
        <section class="card" id="outputCard">
            <span class="step-label">Module 04</span>
            <h2 class="card-title">Результат генерации</h2>
            <div id="downloadWrap" class="download-zone">
                <a id="downloadLink" class="download-link" href="#">[ СКАЧАТЬ_ГОТОВЫЙ_КАТАЛОГ ]</a>
                <div class="hint">Файл: Price_List_Interactive.xlsx</div>
            </div>
            <div id="downloadHint" class="hint" style="text-align:center;">Ожидание завершения Module 03...</div>
        </section>

        <footer style="text-align: center; color: #444; font-size: 0.7rem; margin-top: 40px;">
            TERMINAL_INTERFACE_V2 // 2024 // SMART_OPS_AUTOMATION
        </footer>
    </div>

    <script>
        // --- UI EFFECTS ---
        const canvas = document.getElementById('matrix');
        const ctx = canvas.getContext('2d');
        canvas.width = window.innerWidth; canvas.height = window.innerHeight;
        const chars = "010101010101";
        const fontSize = 14;
        const columns = canvas.width / fontSize;
        const drops = Array(Math.floor(columns)).fill(1);

        function drawMatrix() {
            ctx.fillStyle = "rgba(0, 0, 0, 0.05)"; ctx.fillRect(0, 0, canvas.width, canvas.height);
            ctx.fillStyle = "#00f3ff"; ctx.font = fontSize + "px monospace";
            for (let i = 0; i < drops.length; i++) {
                const text = chars.charAt(Math.floor(Math.random() * chars.length));
                ctx.fillText(text, i * fontSize, drops[i] * fontSize);
                if (drops[i] * fontSize > canvas.height && Math.random() > 0.975) drops[i] = 0;
                drops[i]++;
            }
        }
        setInterval(drawMatrix, 50);

        function typeEffect(id, text, speed = 100) {
            let i = 0;
            const el = document.getElementById(id);
            function run() {
                if (i < text.length) { el.textContent += text.charAt(i); i++; setTimeout(run, speed); }
            }
            run();
        }
        typeEffect('main-title', 'ТД АЛЬЯНС', 150);
        setTimeout(() => typeEffect('sub-title', 'Автоматизированная ETL-система обработки прайс-листов', 50), 1000);


        // --- LOGIC (Kept from original) ---
        const REQUIRED = [
            "Анком.xls", "АРГО Бакалея.xls", "АРГО заморозка.xls", "АРГО ФРОВ.xls",
            "Продстар.xlsx", "ТД ТРИО.xlsx", "Юпитер Холл.xlsx"
        ];
        const RESULT_FILE = "Price_List_Interactive.xlsx";
        const allowedNames = new Set(REQUIRED);

        const dropZone = document.getElementById('dropZone');
        const fileInput = document.getElementById('fileInput');
        const uploadErrorEl = document.getElementById('uploadError');
        const readyText = document.getElementById('readyText');
        const runBtn = document.getElementById('runBtn');
        const percentInput = document.getElementById('percentInput');
        const statusText = document.getElementById('statusText');
        const uploadProgressBar = document.getElementById('uploadProgressBar');
        const uploadProgressText = document.getElementById('uploadProgressText');
        const jobProgressBar = document.getElementById('jobProgressBar');
        const jobProgressText = document.getElementById('jobProgressText');
        const downloadWrap = document.getElementById('downloadWrap');
        const downloadHint = document.getElementById('downloadHint');
        const downloadLink = document.getElementById('downloadLink');

        let timer = null;
        let syntheticProgress = 0;

        async function refreshReady() {
            const r = await fetch('/api/ready');
            const data = await r.json();
            runBtn.disabled = !data.all_ready;
            
            readyText.innerHTML = '';
            data.required.forEach(name => {
                const ok = data.present.includes(name);
                const div = document.createElement('div');
                div.className = 'file-item ' + (ok ? 'ok' : 'missing');
                div.textContent = (ok ? '[✓] ' : '[ ] ') + name;
                readyText.appendChild(div);
            });
        }

        async function uploadFiles(fileList) {
            uploadErrorEl.textContent = '';
            const files = Array.from(fileList || []);
            if (!files.length) return;

            const invalid = files.map(f => f.name).filter(n => !allowedNames.has(n));
            if (invalid.length) {
                uploadErrorEl.textContent = 'ERROR: INVALID_FILENAMES -> ' + invalid.join(', ');
                return;
            }

            document.getElementById('uploadProgressWrap').style.display = 'block';
            const formData = new FormData();
            for (const f of files) formData.append('files', f);

            await new Promise((resolve, reject) => {
                const xhr = new XMLHttpRequest();
                xhr.open('POST', '/api/upload', true);
                xhr.upload.onprogress = (ev) => {
                    if (!ev.lengthComputable) return;
                    const pct = Math.round((ev.loaded / ev.total) * 100);
                    uploadProgressBar.style.width = pct + '%';
                    uploadProgressText.textContent = 'UPLOAD_SEQUENCE: ' + pct + '%';
                };
                xhr.onload = () => {
                    if (xhr.status >= 200 && xhr.status < 300) resolve();
                    else reject(new Error('UPLOAD_FAILED'));
                };
                xhr.onerror = () => reject(new Error('NETWORK_ERROR'));
                xhr.send(formData);
            });
        }

        dropZone.onclick = () => fileInput.click();
        dropZone.ondragover = (e) => { e.preventDefault(); dropZone.classList.add('dragover'); };
        dropZone.ondragleave = () => dropZone.classList.remove('dragover');
        dropZone.ondrop = async (e) => {
            e.preventDefault(); dropZone.classList.remove('dragover');
            try { await uploadFiles(e.dataTransfer.files); await refreshReady(); }
            catch (err) { uploadErrorEl.textContent = String(err); }
        };
        fileInput.onchange = async () => {
            try { await uploadFiles(fileInput.files); await refreshReady(); }
            catch (err) { uploadErrorEl.textContent = String(err); }
            finally { fileInput.value = ''; }
        };

        async function pollJob(jobId) {
            const r = await fetch('/api/jobs/' + encodeURIComponent(jobId));
            const data = await r.json();
            
            if (syntheticProgress < 95) syntheticProgress += 2;
            jobProgressBar.style.width = syntheticProgress + '%';
            jobProgressText.textContent = 'PROCESSING: ' + syntheticProgress + '%';
            statusText.textContent = '>> ' + (data.status).toUpperCase();

            if (data.status === 'done') {
                jobProgressBar.style.width = '100%';
                jobProgressText.textContent = 'COMPLETE: 100%';
                clearInterval(timer);
                downloadLink.href = '/download?file=' + encodeURIComponent(RESULT_FILE);
                downloadWrap.style.display = 'block';
                downloadHint.style.display = 'none';
            } else if (data.status === 'error') {
                clearInterval(timer);
                statusText.textContent = '>> ERROR: ' + (data.error || 'UNKNOWN');
                statusText.style.color = 'var(--error)';
            }
        }

        runBtn.onclick = async () => {
            runBtn.disabled = true;
            syntheticProgress = 0;
            downloadWrap.style.display = 'none';
            downloadHint.style.display = 'block';
            
            try {
                const r = await fetch('/api/run', {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({ percent: parseFloat(percentInput.value) || 0 })
                });
                const data = await r.json();
                timer = setInterval(() => pollJob(data.job_id), 1500);
            } catch (e) {
                statusText.textContent = '>> FAILED_TO_START';
                runBtn.disabled = false;
            }
        };

        document.getElementById('minusBtn').onclick = () => percentInput.stepDown();
        document.getElementById('plusBtn').onclick = () => percentInput.stepUp();

        refreshReady().catch(console.error);
    </script>
</body>
</html>
"""
    html = html.replace("__APP_TITLE__", APP_TITLE)
    return HTMLResponse(html)


# --- Остальные эндпоинты остаются без изменений ---
@app.post("/api/run")
def api_run(req: RunRequest) -> JSONResponse:
    status = _collect_upload_status()
    if not status["all_ready"]:
        raise HTTPException(
            status_code=400,
            detail=f"Не загружены файлы: {', '.join(status['missing'])}",
        )

    job_id = uuid.uuid4().hex
    with _jobs_lock:
        _jobs[job_id] = {
            "status": "queued",
            "logs": "",
            "result_files": [],
            "error": None,
        }

    t = threading.Thread(
        target=_run_pipeline, args=(job_id, float(req.percent)), daemon=True
    )
    t.start()
    return JSONResponse({"job_id": job_id})


@app.get("/api/ready")
def api_ready() -> JSONResponse:
    return JSONResponse(_collect_upload_status())


@app.post("/api/upload")
async def api_upload(files: List[UploadFile] = File(...)) -> JSONResponse:
    if not files:
        raise HTTPException(status_code=400, detail="Файлы не переданы")

    allowed = set(REQUIRED_UPLOAD_FILES)
    received_names = [f.filename for f in files]
    invalid = [name for name in received_names if name not in allowed]
    if invalid:
        raise HTTPException(
            status_code=400,
            detail=f"Недопустимые имена файлов: {', '.join(invalid)}",
        )

    UPLOAD_DIR.mkdir(parents=True, exist_ok=True)

    saved: List[str] = []
    for upload_file in files:
        dest_path = UPLOAD_DIR / upload_file.filename
        with open(dest_path, "wb") as out_f:
            shutil.copyfileobj(upload_file.file, out_f)
        saved.append(upload_file.filename)

    return JSONResponse({"saved": saved, "unique_saved": sorted(set(saved))})


@app.get("/api/jobs/{job_id}")
def api_job(job_id: str) -> JSONResponse:
    with _jobs_lock:
        job = _jobs.get(job_id)
        if not job:
            raise HTTPException(status_code=404, detail="Job not found")
        return JSONResponse(
            {
                "job_id": job_id,
                "status": job.get("status"),
                "logs": job.get("logs", ""),
                "result_files": job.get("result_files", []),
                "error": job.get("error"),
            }
        )


@app.get("/download")
def download(file: str) -> FileResponse:
    rel = file.replace("\\", "/")
    if rel not in ALLOWED_DOWNLOADS:
        raise HTTPException(status_code=400, detail="File is not allowed to download")

    p = PROJECT_ROOT / rel
    if not p.exists():
        raise HTTPException(status_code=404, detail="File not found yet")

    if rel == RESULT_FILE:
        date_str = datetime.now().strftime("%d.%m.%Y")
        download_name = f"Каталог ООО ТД Альянс {date_str}.xlsx"
    else:
        download_name = p.name

    return FileResponse(
        path=str(p),
        media_type="application/octet-stream",
        filename=download_name,
    )


@app.get("/api/outputs")
def api_outputs() -> JSONResponse:
    return JSONResponse(
        {"allowed": sorted(ALLOWED_DOWNLOADS), "available": _collect_outputs()}
    )
