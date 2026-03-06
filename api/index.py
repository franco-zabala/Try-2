"""
api/index.py
============
Punto de entrada de la API Flask para Vercel.

Endpoints:
  GET  /          → interfaz HTML de carga de archivos
  POST /generate  → recibe archivos, devuelve Excel

Vercel ejecuta este archivo como serverless function.
La dependencia openpyxl se instala via requirements.txt.
"""

import sys
import os

# Asegurar que el directorio raíz esté en el path para importar lib/
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

from flask import Flask, jsonify, render_template_string, request, Response
from lib.records_engine import generate_excel_bytes, process_file

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 64 * 1024 * 1024  # 64 MB máximo

# ─────────────────────────────────────────────────────────────────────────────
# HTML DE LA INTERFAZ
# ─────────────────────────────────────────────────────────────────────────────

HTML = """<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Récords CADA – Generador de base de datos</title>
  <style>
    @import url('https://fonts.googleapis.com/css2?family=Bebas+Neue&family=IBM+Plex+Mono:wght@400;600&family=IBM+Plex+Sans:ital,wght@0,300;0,600;1,300&display=swap');

    *, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }

    :root {
      --navy:   #001F5B;
      --blue:   #003087;
      --water:  #0057A8;
      --accent: #00C4FF;
      --green:  #1B5E20;
      --white:  #F5F8FF;
      --grey:   #8899BB;
      --dark:   #060D1F;
    }

    body {
      background: var(--dark);
      color: var(--white);
      font-family: 'IBM Plex Sans', sans-serif;
      font-weight: 300;
      min-height: 100vh;
      display: flex;
      flex-direction: column;
      align-items: center;
      padding: 3rem 1.5rem 5rem;
      background-image:
        radial-gradient(ellipse 80% 40% at 50% -10%, #003087aa 0%, transparent 70%),
        repeating-linear-gradient(
          0deg,
          transparent,
          transparent 39px,
          #ffffff06 39px,
          #ffffff06 40px
        );
    }

    header {
      text-align: center;
      margin-bottom: 3.5rem;
    }

    .logo-mark {
      font-size: 3rem;
      margin-bottom: .5rem;
      display: block;
    }

    h1 {
      font-family: 'Bebas Neue', sans-serif;
      font-size: clamp(2.2rem, 6vw, 4rem);
      letter-spacing: .08em;
      color: #fff;
      line-height: 1.05;
    }

    h1 span {
      color: var(--accent);
    }

    .sub {
      margin-top: .75rem;
      font-size: .95rem;
      color: var(--grey);
      letter-spacing: .04em;
    }

    /* Drop zone */
    .dropzone {
      width: 100%;
      max-width: 680px;
      border: 2px dashed #1a4a9a;
      border-radius: 16px;
      padding: 3rem 2rem;
      text-align: center;
      cursor: pointer;
      transition: border-color .2s, background .2s;
      background: rgba(0, 48, 135, 0.08);
      position: relative;
    }

    .dropzone:hover, .dropzone.drag-over {
      border-color: var(--accent);
      background: rgba(0, 196, 255, 0.06);
    }

    .dropzone input[type="file"] {
      position: absolute;
      inset: 0;
      opacity: 0;
      cursor: pointer;
      width: 100%;
      height: 100%;
    }

    .dz-icon { font-size: 2.5rem; margin-bottom: 1rem; display: block; }

    .dz-label {
      font-size: 1.05rem;
      color: #aac4ee;
    }

    .dz-hint {
      font-size: .8rem;
      color: var(--grey);
      margin-top: .5rem;
      font-family: 'IBM Plex Mono', monospace;
    }

    /* File list */
    #file-list {
      width: 100%;
      max-width: 680px;
      margin-top: 1.25rem;
      display: flex;
      flex-direction: column;
      gap: .5rem;
    }

    .file-item {
      background: rgba(255,255,255,.04);
      border: 1px solid #1a3a6a;
      border-radius: 8px;
      padding: .6rem 1rem;
      display: flex;
      align-items: center;
      gap: .75rem;
      font-family: 'IBM Plex Mono', monospace;
      font-size: .8rem;
      color: #aac4ee;
    }

    .file-item .remove {
      margin-left: auto;
      background: none;
      border: none;
      color: var(--grey);
      cursor: pointer;
      font-size: 1rem;
      line-height: 1;
      padding: 0 .25rem;
      transition: color .15s;
    }
    .file-item .remove:hover { color: #ff6b6b; }

    /* Generate button */
    #generate-btn {
      margin-top: 2rem;
      padding: .9rem 2.8rem;
      background: linear-gradient(135deg, var(--blue), var(--water));
      color: #fff;
      font-family: 'IBM Plex Sans', sans-serif;
      font-weight: 600;
      font-size: 1rem;
      letter-spacing: .06em;
      border: none;
      border-radius: 10px;
      cursor: pointer;
      transition: opacity .2s, transform .15s, box-shadow .2s;
      box-shadow: 0 4px 24px #003087aa;
      display: none;
    }

    #generate-btn:hover {
      opacity: .9;
      transform: translateY(-1px);
      box-shadow: 0 8px 32px #003087cc;
    }

    #generate-btn:active { transform: translateY(0); }
    #generate-btn:disabled { opacity: .45; cursor: not-allowed; transform: none; }

    /* Status */
    #status {
      margin-top: 1.5rem;
      font-family: 'IBM Plex Mono', monospace;
      font-size: .85rem;
      min-height: 1.4rem;
      color: var(--accent);
      text-align: center;
    }

    #status.error { color: #ff6b6b; }

    /* Progress bar */
    #progress-wrap {
      width: 100%;
      max-width: 680px;
      height: 4px;
      background: #1a3a6a;
      border-radius: 2px;
      margin-top: .75rem;
      overflow: hidden;
      display: none;
    }

    #progress-bar {
      height: 100%;
      width: 0%;
      background: linear-gradient(90deg, var(--water), var(--accent));
      border-radius: 2px;
      transition: width .3s ease;
    }

    /* Info strip */
    .info-strip {
      width: 100%;
      max-width: 680px;
      margin-top: 3rem;
      padding: 1.25rem 1.5rem;
      background: rgba(0, 48, 135, 0.12);
      border: 1px solid #1a3a6a;
      border-radius: 12px;
      font-size: .82rem;
      color: var(--grey);
      line-height: 1.7;
    }

    .info-strip strong { color: #aac4ee; font-weight: 600; }
    .info-strip code {
      background: rgba(255,255,255,.06);
      padding: .1rem .4rem;
      border-radius: 4px;
      font-family: 'IBM Plex Mono', monospace;
      font-size: .78rem;
    }

    footer {
      margin-top: 4rem;
      font-size: .75rem;
      color: #3a5080;
      text-align: center;
      letter-spacing: .04em;
    }
  </style>
</head>
<body>

<header>
  <span class="logo-mark">🏊</span>
  <h1>RÉCORDS NACIONALES<br><span>NATACIÓN ARGENTINA</span></h1>
  <p class="sub">Confederación Argentina de Deportes Acuáticos · HY-TEK TEAM MANAGER 8.0</p>
</header>

<label class="dropzone" id="dropzone">
  <input type="file" id="file-input" multiple accept=".pdf" />
  <span class="dz-icon">📂</span>
  <span class="dz-label">Arrastrá los archivos de la CADA aquí<br>o hacé clic para seleccionarlos</span>
  <span class="dz-hint">Podés subir múltiples archivos a la vez · Formato .pdf de HY-TEK</span>
</label>

<div id="file-list"></div>

<button id="generate-btn">⬇ Generar Excel</button>

<div id="progress-wrap"><div id="progress-bar"></div></div>
<div id="status"></div>

<div class="info-strip">
  <strong>¿Cómo funciona?</strong><br>
  Subí los archivos <code>.pdf</code> descargados desde HY-TEK TEAM MANAGER.
  El sistema los procesa automáticamente, unifica todas las categorías y genera
  una base de datos Excel con formato profesional, filtros y hojas separadas
  para <strong>Récords Principales</strong> y <strong>Masters</strong>.<br><br>
  <strong>Categorías soportadas:</strong> Absolutos · Juniors · Juveniles · Cadetes · Menores · Masters<br>
  <strong>Piletas:</strong> Larga (LC 50m) · Corta (SC 25m)
</div>

<footer>
  Generador automático de base de datos · CADA · Argentina
</footer>

<script>
  const dropzone   = document.getElementById('dropzone');
  const fileInput  = document.getElementById('file-input');
  const fileList   = document.getElementById('file-list');
  const genBtn     = document.getElementById('generate-btn');
  const status     = document.getElementById('status');
  const progWrap   = document.getElementById('progress-wrap');
  const progBar    = document.getElementById('progress-bar');

  let selectedFiles = [];

  // Drag & drop visual
  dropzone.addEventListener('dragover', e => { e.preventDefault(); dropzone.classList.add('drag-over'); });
  dropzone.addEventListener('dragleave', () => dropzone.classList.remove('drag-over'));
  dropzone.addEventListener('drop', e => {
    e.preventDefault();
    dropzone.classList.remove('drag-over');
    addFiles([...e.dataTransfer.files]);
  });

  fileInput.addEventListener('change', () => {
    addFiles([...fileInput.files]);
    fileInput.value = '';
  });

  function addFiles(newFiles) {
    newFiles.forEach(f => {
      if (!selectedFiles.find(x => x.name === f.name)) {
        selectedFiles.push(f);
      }
    });
    renderFileList();
  }

  function removeFile(name) {
    selectedFiles = selectedFiles.filter(f => f.name !== name);
    renderFileList();
  }

  function renderFileList() {
    fileList.innerHTML = '';
    selectedFiles.forEach(f => {
      const item = document.createElement('div');
      item.className = 'file-item';
      const size = (f.size / 1024).toFixed(0);
      item.innerHTML = `<span>📄</span><span>${f.name}</span><span style="color:#3a5080">${size} KB</span>
        <button class="remove" onclick="removeFile('${f.name}')">✕</button>`;
      fileList.appendChild(item);
    });
    genBtn.style.display = selectedFiles.length > 0 ? 'inline-block' : 'none';
    setStatus('');
  }

  function setStatus(msg, isError=false) {
    status.textContent = msg;
    status.className   = isError ? 'error' : '';
  }

  genBtn.addEventListener('click', async () => {
    if (!selectedFiles.length) return;

    genBtn.disabled   = true;
    progWrap.style.display = 'block';
    progBar.style.width    = '0%';
    setStatus('Subiendo archivos…');

    const formData = new FormData();
    selectedFiles.forEach(f => formData.append('files', f, f.name));

    try {
      // Simulate progress during upload
      let prog = 0;
      const ticker = setInterval(() => {
        prog = Math.min(prog + 4, 85);
        progBar.style.width = prog + '%';
      }, 120);

      const res = await fetch('/generate', { method: 'POST', body: formData });

      clearInterval(ticker);
      progBar.style.width = '100%';

      if (!res.ok) {
        const err = await res.json().catch(() => ({ error: 'Error desconocido' }));
        throw new Error(err.error || `HTTP ${res.status}`);
      }

      const blob      = await res.blob();
      const url       = URL.createObjectURL(blob);
      const anchor    = document.createElement('a');
      anchor.href     = url;
      anchor.download = 'records_nacionales_natacion_argentina.xlsx';
      anchor.click();
      URL.revokeObjectURL(url);

      setStatus('✅ Excel generado y descargado correctamente.');
    } catch (err) {
      setStatus('❌ ' + err.message, true);
    } finally {
      genBtn.disabled = false;
      setTimeout(() => { progWrap.style.display = 'none'; progBar.style.width = '0%'; }, 1500);
    }
  });
</script>
</body>
</html>"""


# ─────────────────────────────────────────────────────────────────────────────
# RUTAS
# ─────────────────────────────────────────────────────────────────────────────

@app.route("/", methods=["GET"])
def index():
    return HTML, 200, {"Content-Type": "text/html; charset=utf-8"}


@app.route("/generate", methods=["POST"])
def generate():
    uploaded = request.files.getlist("files")

    if not uploaded or all(f.filename == "" for f in uploaded):
        return jsonify({"error": "No se recibió ningún archivo."}), 400

    all_records = []
    errors      = []

    for file_obj in uploaded:
        if not file_obj.filename:
            continue
        try:
            file_bytes = file_obj.read()
            records    = process_file(file_obj.filename, file_bytes)
            all_records.extend(records)
        except ValueError as e:
            errors.append(str(e))
        except Exception as e:
            errors.append(f"Error inesperado en '{file_obj.filename}': {e}")

    if not all_records:
        msg = " | ".join(errors) if errors else "No se pudieron extraer registros de los archivos enviados."
        return jsonify({"error": msg}), 422

    try:
        excel_bytes = generate_excel_bytes(all_records)
    except Exception as e:
        return jsonify({"error": f"Error al generar el Excel: {e}"}), 500

    warnings = f" ({len(errors)} archivo(s) con error)" if errors else ""
    filename = "records_nacionales_natacion_argentina.xlsx"

    return Response(
        excel_bytes,
        status=200,
        headers={
            "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            "Content-Disposition": f'attachment; filename="{filename}"',
            "X-Records-Count": str(len(all_records)),
            "X-Warnings": warnings,
        },
    )


# Para desarrollo local solamente (Vercel no usa esto)
if __name__ == "__main__":
    app.run(debug=True, port=5000)
