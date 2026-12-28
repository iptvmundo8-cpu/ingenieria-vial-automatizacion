#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Interfaz web local (Flask) para el Empaquetador Final de Memorias y Anejos.

Arranca en http://127.0.0.1:5050 y abre el navegador automáticamente.
"""

from __future__ import annotations

import argparse
import json
import os
import sys
import tempfile
import threading
import uuid
import webbrowser
from pathlib import Path
from typing import Any, Dict

from flask import Flask, jsonify, render_template, request, send_file
from werkzeug.utils import secure_filename

# Asegurar que scripts/ esté en sys.path al ejecutar desde la raíz o desde scripts/
SCRIPTS_DIR = Path(__file__).resolve().parent
REPO_ROOT = SCRIPTS_DIR.parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from comparar_revisiones import (  # noqa: E402
    DEFAULT_SALIDA as DEFAULT_SALIDA_COMP,
    comparar_archivos,
    listar_hojas_excel,
)
from empaquetar_proyecto import (  # noqa: E402
    construir_config_desde_carpeta,
    empaquetar_proyecto,
)

app = Flask(__name__, template_folder=str(SCRIPTS_DIR / "templates"))

DEFAULT_ENTRADA = "entrada/cierre_proyecto"
DEFAULT_SALIDA = "salidas/Proyecto_Final"

JOBS: Dict[str, Dict[str, Any]] = {}
JOBS_LOCK = threading.Lock()


@app.get("/")
def index():
    return render_template(
        "empaquetador.html",
        active_tab="empaquetador",
        default_entrada=DEFAULT_ENTRADA,
        default_salida=DEFAULT_SALIDA,
    )


@app.get("/comparador")
def comparador():
    return render_template(
        "comparador.html",
        active_tab="comparador",
        default_salida_comp=DEFAULT_SALIDA_COMP,
    )


def _clean_upload_name(filename: str, fallback: str) -> str:
    clean = Path(filename).name
    if not clean or clean in (".", ".."):
        clean = secure_filename(filename) or fallback
    return clean


@app.post("/api/comparador/sheets")
def api_comparador_sheets():
    f = request.files.get("file")
    if not f or not f.filename:
        return jsonify({"sheets": []})
    ext = Path(f.filename).suffix.lower()
    if ext not in (".xlsx", ".xlsm"):
        return jsonify({"sheets": []})
    try:
        with tempfile.TemporaryDirectory() as tmpdir:
            dst = Path(tmpdir) / _clean_upload_name(f.filename, "libro.xlsx")
            f.save(str(dst))
            sheets = listar_hojas_excel(dst)
        return jsonify({"sheets": sheets})
    except Exception as exc:
        return jsonify({"sheets": [], "error": str(exc)}), 400


@app.post("/api/comparador/run")
def api_comparador_run():
    f1 = request.files.get("v1")
    f2 = request.files.get("v2")
    if not f1 or not f1.filename or not f2 or not f2.filename:
        return jsonify({"error": "Debes seleccionar tanto el Archivo v1 (Base) como el Archivo v2 (Revisión)."}), 400

    tipo = (request.form.get("tipo") or "auto").strip().lower()
    hoja = (request.form.get("hoja") or "").strip() or None
    tol_raw = (request.form.get("tolerancia") or "").strip()
    tolerancia = None
    if tol_raw:
        try:
            tolerancia = float(tol_raw.replace(",", "."))
        except ValueError:
            return jsonify({"error": f"Tolerancia numérica inválida: '{tol_raw}'"}), 400

    salida_str = (request.form.get("carpeta_salida") or DEFAULT_SALIDA_COMP).strip()
    salida_dir = Path(salida_str)
    if not salida_dir.is_absolute():
        salida_dir = REPO_ROOT / salida_dir

    try:
        with tempfile.TemporaryDirectory() as tmpdir:
            tmp_root = Path(tmpdir)
            d1 = tmp_root / "v1"
            d2 = tmp_root / "v2"
            d1.mkdir()
            d2.mkdir()
            p1 = d1 / _clean_upload_name(f1.filename, "v1")
            p2 = d2 / _clean_upload_name(f2.filename, "v2")
            f1.save(str(p1))
            f2.save(str(p2))

            resultado = comparar_archivos(
                v1=p1,
                v2=p2,
                tipo=tipo,
                hoja=hoja,
                tolerancia=tolerancia,
                carpeta_salida=salida_dir,
            )
            resultado["carpeta_salida"] = str(salida_dir.resolve())
        return jsonify(resultado)
    except Exception as exc:
        return jsonify({"error": str(exc)}), 400


@app.post("/api/pick_folder")
def api_pick_folder():
    """Abre un selector nativo de carpeta en Windows si tkinter está disponible."""
    try:
        import tkinter as tk
        from tkinter import filedialog

        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        folder = filedialog.askdirectory(title="Seleccionar carpeta de documentos del proyecto")
        root.destroy()
        return jsonify({"folder": folder or ""})
    except Exception as exc:
        return jsonify({"folder": "", "error": str(exc)})


@app.post("/api/scan_folder")
def api_scan_folder():
    data = request.get_json(silent=True) or {}
    carpeta_str = (data.get("carpeta_entrada") or DEFAULT_ENTRADA).strip()
    carpeta = Path(carpeta_str)
    if not carpeta.is_absolute():
        carpeta = REPO_ROOT / carpeta
    if not carpeta.exists():
        carpeta.mkdir(parents=True, exist_ok=True)
    cfg = construir_config_desde_carpeta(carpeta, REPO_ROOT / DEFAULT_SALIDA)
    return jsonify({"documentos": cfg["documentos"], "carpeta_resuelta": str(carpeta)})


@app.post("/api/upload")
def api_upload():
    carpeta_str = (request.form.get("carpeta_entrada") or DEFAULT_ENTRADA).strip()
    carpeta = Path(carpeta_str)
    if not carpeta.is_absolute():
        carpeta = REPO_ROOT / carpeta
    carpeta.mkdir(parents=True, exist_ok=True)

    files = request.files.getlist("files")
    uploaded = []
    for f in files:
        if not f.filename:
            continue
        ext = Path(f.filename).suffix.lower()
        if ext not in (".docx", ".pdf"):
            continue
        safe_name = secure_filename(f.filename) or f.filename
        # Conservar caracteres unicode si secure_filename recorta demasiado, evitando traversal
        clean_name = Path(f.filename).name
        if not clean_name or clean_name in (".", ".."):
            clean_name = safe_name
        dst = carpeta / clean_name
        f.save(str(dst))
        uploaded.append(clean_name)
    return jsonify({"uploaded": uploaded})


@app.post("/api/save_config")
def api_save_config():
    cfg = request.get_json(silent=True)
    if not isinstance(cfg, dict):
        return jsonify({"error": "JSON inválido"}), 400
    carpeta_str = (cfg.get("opciones", {}).get("carpeta_entrada") or DEFAULT_ENTRADA).strip()
    carpeta = Path(carpeta_str)
    if not carpeta.is_absolute():
        carpeta = REPO_ROOT / carpeta
    carpeta.mkdir(parents=True, exist_ok=True)
    out_path = carpeta / "orden_proyecto.json"
    out_path.write_text(json.dumps(cfg, indent=2, ensure_ascii=False), encoding="utf-8")
    return jsonify({"ok": True, "path": str(out_path)})


@app.post("/api/load_config")
def api_load_config():
    data = request.get_json(silent=True) or {}
    carpeta_str = (data.get("carpeta_entrada") or DEFAULT_ENTRADA).strip()
    carpeta = Path(carpeta_str)
    if not carpeta.is_absolute():
        carpeta = REPO_ROOT / carpeta
    candidatos = [
        carpeta / "orden_proyecto.json",
        REPO_ROOT / "plantillas" / "empaquetador" / "orden_proyecto_ejemplo.json",
    ]
    for c in candidatos:
        if c.is_file():
            cfg = json.loads(c.read_text(encoding="utf-8"))
            return jsonify({"config": cfg, "path": str(c)})
    return jsonify({"error": "No se encontró orden_proyecto.json"}), 404


@app.post("/api/run")
def api_run():
    payload = request.get_json(silent=True) or {}
    cfg = payload.get("config")
    solo_qa = bool(payload.get("solo_qa", False))
    if not isinstance(cfg, dict):
        return jsonify({"error": "Configuración inválida"}), 400

    # Resolver rutas relativas respecto a REPO_ROOT
    opciones = cfg.setdefault("opciones", {})
    for key, default_rel in (("carpeta_entrada", DEFAULT_ENTRADA), ("carpeta_salida", DEFAULT_SALIDA)):
        val = (opciones.get(key) or default_rel).strip()
        p = Path(val)
        if not p.is_absolute():
            opciones[key] = str((REPO_ROOT / p).resolve())

    proyecto = cfg.setdefault("proyecto", {})
    for img_key in ("logo_estudio", "escudo_municipal"):
        val = (proyecto.get(img_key) or "").strip()
        if val and not Path(val).is_absolute():
            proyecto[img_key] = str((REPO_ROOT / val).resolve())

    job_id = uuid.uuid4().hex[:12]
    with JOBS_LOCK:
        JOBS[job_id] = {
            "status": "running",
            "progress": 1,
            "message": "Iniciando...",
            "logs": ["Proceso iniciado..."],
            "result": None,
            "error": None,
        }

    def _worker():
        def _cb(pct: int, msg: str):
            with JOBS_LOCK:
                job = JOBS[job_id]
                job["progress"] = pct
                job["message"] = msg
                if not job["logs"] or job["logs"][-1] != msg:
                    job["logs"].append(msg)

        try:
            res = empaquetar_proyecto(cfg, solo_qa=solo_qa, progress_cb=_cb)
            with JOBS_LOCK:
                JOBS[job_id]["status"] = "done"
                JOBS[job_id]["progress"] = 100
                JOBS[job_id]["message"] = "Completado."
                JOBS[job_id]["result"] = res
        except Exception as exc:
            with JOBS_LOCK:
                JOBS[job_id]["status"] = "error"
                JOBS[job_id]["error"] = str(exc)
                JOBS[job_id]["logs"].append(f"ERROR: {exc}")

    threading.Thread(target=_worker, daemon=True).start()
    return jsonify({"job_id": job_id})


@app.get("/api/status/<job_id>")
def api_status(job_id: str):
    with JOBS_LOCK:
        job = JOBS.get(job_id)
        if not job:
            return jsonify({"error": "Trabajo no encontrado"}), 404
        return jsonify(job)


@app.post("/api/open_folder")
def api_open_folder():
    data = request.get_json(silent=True) or {}
    p_str = (data.get("path") or DEFAULT_SALIDA).strip()
    p = Path(p_str)
    if not p.is_absolute():
        p = REPO_ROOT / p
    p.mkdir(parents=True, exist_ok=True)
    if sys.platform.startswith("win"):
        os.startfile(str(p))
    return jsonify({"ok": True, "path": str(p)})


@app.get("/api/download")
def api_download():
    raw_path = request.args.get("path", "")
    if not raw_path:
        return jsonify({"error": "Falta parámetro path"}), 400
    p = Path(raw_path).resolve()
    if not p.is_file():
        return jsonify({"error": "Archivo no encontrado"}), 404
    return send_file(str(p), as_attachment=True)


def main() -> int:
    parser = argparse.ArgumentParser(description="Interfaz web local del Empaquetador Final.")
    parser.add_argument("--host", default="127.0.0.1")
    parser.add_argument("--port", type=int, default=5050)
    parser.add_argument("--no-browser", action="store_true", help="No abrir el navegador automáticamente")
    args = parser.parse_args()

    url = f"http://{args.host}:{args.port}"
    print(f"Empaquetador Final escuchando en {url}")
    if not args.no_browser:
        threading.Timer(1.0, lambda: webbrowser.open(url)).start()

    app.run(host=args.host, port=args.port, debug=False, use_reloader=False)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
