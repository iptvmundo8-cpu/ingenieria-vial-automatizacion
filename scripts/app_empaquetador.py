#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Interfaz web local (Flask) para el Empaquetador Final de Memorias y Anejos.

Arranca en http://127.0.0.1:5050 y abre el navegador automáticamente.
"""

from __future__ import annotations

import argparse
import json
import os
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import uuid
import webbrowser
from pathlib import Path
from typing import Any, Dict, List, Tuple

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
SALIDAS_ROOT = (REPO_ROOT / "salidas").resolve()
WEB_UPLOADS_ROOT = REPO_ROOT / "entrada" / "web_uploads"

JOBS: Dict[str, Dict[str, Any]] = {}
JOBS_LOCK = threading.Lock()

# ---------------------------------------------------------------------------
# Registro declarativo de generadores (mapeado 1:1 a los argparse reales)
# ---------------------------------------------------------------------------
GENERADORES: List[Dict[str, Any]] = [
    {
        "id": "senalizacion",
        "nombre": "Señalización (Anejo 8)",
        "icono": "🚦",
        "script": "generar_anejo_senalizacion.py",
        "categoria": "Anejos",
        "descripcion": "Genera el Anejo 8 de Señalización (Word) y las mediciones CIECBC3_2026 (Excel) desde un plano DXF.",
        "carpeta_salida_defecto": "salidas/Anejo Senalizacion",
        "salida_flag": None,
        "tiene_ejemplo": True,
        "nota_ejemplo": "Usa el DXF local de entrada/señalizacion/ (si existe) con valores típicos de vía urbana.",
        "campos": [
            {
                "name": "dxf",
                "label": "Plano DXF de señalización",
                "type": "file",
                "accept": ".dxf",
                "flag": "--dxf",
                "required": False,
                "help": "Si se omite, el script autodetecta el DXF en entrada/senalizacion/ o entrada/señalizacion/.",
            },
            {
                "name": "proyecto",
                "label": "Nombre del proyecto",
                "type": "text",
                "flag": "--proyecto",
                "default": "",
                "placeholder": "Ej. Mejora de Accesibilidad PMR",
                "help": "Si se omite, inserta [NOMBRE DEL PROYECTO] en rojo.",
            },
            {
                "name": "municipio",
                "label": "Municipio",
                "type": "text",
                "flag": "--municipio",
                "default": "Ingenio",
                "help": "Municipio para adaptar la Ordenanza municipal.",
            },
            {
                "name": "tipo_via",
                "label": "Tipo de vía (Norma 8.1-IC)",
                "type": "select",
                "flag": "--tipo-via",
                "default": "urbano",
                "options": [
                    {"value": "urbano", "label": "Urbano"},
                    {"value": "travesia", "label": "Travesía"},
                    {"value": "convencional", "label": "Convencional"},
                    {"value": "autovia", "label": "Autovía"},
                ],
            },
            {
                "name": "velocidad",
                "label": "Velocidad máxima (km/h)",
                "type": "number",
                "flag": "--velocidad",
                "default": 30,
                "step": 10,
                "min": 10,
                "max": 120,
            },
            {
                "name": "base_horizontal",
                "label": "Base de líneas horizontales",
                "type": "select",
                "flag": "--base-horizontal",
                "default": "general",
                "options": [
                    {"value": "general", "label": "Base General (respaldo: Viales)"},
                    {"value": "viales", "label": "Base Viales"},
                ],
            },
            {
                "name": "no_reflectante",
                "label": "Usar partidas no reflectantes (--no-reflectante)",
                "type": "checkbox",
                "flag": "--no-reflectante",
                "default": False,
                "help": "Por defecto genera marcas reflectantes; marca esta casilla para usar no reflectantes.",
            },
            {
                "name": "base_presupuesto",
                "label": "Excel base de precios CIECBC3_2026 (opcional)",
                "type": "file",
                "accept": ".xlsx",
                "flag": "--base-presupuesto",
                "required": False,
                "help": "Por defecto usa plantillas/BASE DE SENALIZACION.xlsx.",
            },
            {
                "name": "plantilla_word",
                "label": "Plantilla Word base (opcional)",
                "type": "file",
                "accept": ".docx",
                "flag": "--plantilla-word",
                "required": False,
                "help": "Por defecto usa plantillas/Anejo 8. Señalización_RB.docx.",
            },
        ],
    },
    {
        "id": "drenaje",
        "nombre": "Drenaje Superficial (5.2-IC)",
        "icono": "💧",
        "script": "calcular_drenaje_5_2_ic.py",
        "categoria": "Cálculos",
        "descripcion": "Análisis hidrológico e hidráulico (Norma 5.2-IC) desde Excel de parámetros (hoja Parametros_5_2_IC) y DXF.",
        "carpeta_salida_defecto": "salidas/Calculo de drenaje, escurrentia sobre carretera y ODTs",
        "salida_flag": "--salidas",
        "tiene_ejemplo": True,
        "nota_ejemplo": "Genera un Excel Parametros_5_2_IC y un DXF topográfico sintético de prueba en entrada/web_uploads/drenaje/.",
        "campos": [
            {
                "name": "excel",
                "label": "Excel de parámetros (hoja Parametros_5_2_IC)",
                "type": "file",
                "accept": ".xlsx",
                "flag": "--excel",
                "required": True,
                "help": "Columna A = clave, columna C = valor (claves: capa_eje, capas_topo, Pd_T25, Pd_T100, I1_Id, P0 o C_manual).",
            },
            {
                "name": "dxf",
                "label": "Plano DXF topográfico (opcional, sobreescribe el del Excel)",
                "type": "file",
                "accept": ".dxf",
                "flag": "--dxf",
                "required": False,
            },
            {
                "name": "salidas",
                "label": "Carpeta de salida",
                "type": "text",
                "flag": "--salidas",
                "default": "salidas/Calculo de drenaje, escurrentia sobre carretera y ODTs",
            },
        ],
    },
    {
        "id": "trazado",
        "nombre": "Trazado y Perfiles Longitudinales",
        "icono": "📐",
        "script": "generar_anejo_trazado.py",
        "categoria": "Anejos",
        "descripcion": "Genera el perfil longitudinal (DXF), tabla Excel y documento Word de trazado de tubería desde un DXF con topografía.",
        "carpeta_salida_defecto": "salidas/perfil longitudinal",
        "salida_flag": "--salidas",
        "tiene_ejemplo": False,
        "campos": [
            {
                "name": "dxf",
                "label": "Plano DXF con eje y curvas de nivel",
                "type": "file",
                "accept": ".dxf",
                "flag": "--dxf",
                "required": True,
            },
            {
                "name": "capa_eje",
                "label": "Capa del eje de la tubería",
                "type": "text",
                "flag": "--capa-eje",
                "default": "C-ROAD",
            },
            {
                "name": "capa_topo_mayor",
                "label": "Capa de curvas maestras 2D",
                "type": "text",
                "flag": "--capa-topo-mayor",
                "default": "C-TOPO-MAJR",
            },
            {
                "name": "capa_topo_menor",
                "label": "Capa de curvas menores 3D",
                "type": "text",
                "flag": "--capa-topo-menor",
                "default": "Contour_Line_Minor",
            },
            {
                "name": "inicio_x",
                "label": "Inicio X aproximada PK 0+000 (opcional)",
                "type": "number",
                "flag": "--inicio-x",
                "default": "",
                "step": "any",
            },
            {
                "name": "inicio_y",
                "label": "Inicio Y aproximada PK 0+000 (opcional)",
                "type": "number",
                "flag": "--inicio-y",
                "default": "",
                "step": "any",
            },
            {
                "name": "dn",
                "label": "Diámetro nominal DN (mm)",
                "type": "number",
                "flag": "--dn",
                "default": 600,
                "step": 50,
                "min": 50,
            },
            {
                "name": "recubrimiento",
                "label": "Recubrimiento mínimo (m)",
                "type": "number",
                "flag": "--recubrimiento",
                "default": 1.0,
                "step": 0.1,
                "min": 0.1,
            },
            {
                "name": "long_tubo",
                "label": "Longitud comercial del tubo (m)",
                "type": "number",
                "flag": "--long-tubo",
                "default": 6.0,
                "step": 0.5,
                "min": 1.0,
            },
            {
                "name": "prominencia_min",
                "label": "Prominencia mín. ventosas/desagües (m)",
                "type": "number",
                "flag": "--prominencia-min",
                "default": 1.50,
                "step": 0.1,
                "min": 0.1,
            },
            {
                "name": "separacion_min",
                "label": "Separación mín. ventosas/desagües (m)",
                "type": "number",
                "flag": "--separacion-min",
                "default": 100.0,
                "step": 10.0,
                "min": 1.0,
            },
            {
                "name": "salidas",
                "label": "Carpeta de salida",
                "type": "text",
                "flag": "--salidas",
                "default": "salidas/perfil longitudinal",
            },
            {
                "name": "solo_dxf",
                "label": "Solo regenerar DXF del perfil (--solo-dxf)",
                "type": "checkbox",
                "flag": "--solo-dxf",
                "default": False,
            },
            {
                "name": "solo_docx",
                "label": "Solo regenerar documento Word (--solo-docx)",
                "type": "checkbox",
                "flag": "--solo-docx",
                "default": False,
            },
        ],
    },
    {
        "id": "plan_obra",
        "nombre": "Plan de Obra",
        "icono": "📅",
        "script": "generar_plan_obra.py",
        "categoria": "Anejos",
        "descripcion": "Genera Excel económico, cronograma semanal, gráficos PNG y Word del Plan de Obra desde un presupuesto BC3.",
        "carpeta_salida_defecto": "salidas/plan de obra",
        "salida_flag": "--salida",
        "tiene_ejemplo": True,
        "nota_ejemplo": "Crea un presupuesto BC3 sintético de prueba con 4 capítulos y plazo de 4 meses.",
        "campos": [
            {
                "name": "bc3",
                "label": "Presupuesto BC3 (.bc3)",
                "type": "file",
                "accept": ".bc3",
                "flag": None,
                "positional": True,
                "required": True,
                "help": "Se pasa como argumento posicional al script.",
            },
            {
                "name": "meses",
                "label": "Plazo total (meses)",
                "type": "number",
                "flag": "--meses",
                "default": 6,
                "step": 1,
                "min": 1,
                "max": 120,
                "required": True,
            },
            {
                "name": "gg",
                "label": "Gastos Generales (%)",
                "type": "number",
                "flag": "--gg",
                "default": 13.0,
                "step": 0.5,
                "min": 0,
            },
            {
                "name": "bi",
                "label": "Beneficio Industrial (%)",
                "type": "number",
                "flag": "--bi",
                "default": 6.0,
                "step": 0.5,
                "min": 0,
            },
            {
                "name": "igic",
                "label": "IGIC (%)",
                "type": "number",
                "flag": "--igic",
                "default": 7.0,
                "step": 0.5,
                "min": 0,
            },
            {
                "name": "cuadrilla",
                "label": "Cuadrilla de referencia (opcional)",
                "type": "text",
                "flag": "--cuadrilla",
                "default": "",
                "placeholder": "Ej. 1 encargado, 2 oficiales, 3 peones",
            },
            {
                "name": "salida",
                "label": "Carpeta de salida",
                "type": "text",
                "flag": "--salida",
                "default": "salidas/plan de obra",
            },
        ],
    },
    {
        "id": "pptp",
        "nombre": "Pliego PPTP (Doc. Nº3)",
        "icono": "📘",
        "script": "generar_pptp.py",
        "categoria": "Documentos",
        "descripcion": "Adapta el Pliego de Prescripciones Técnicas Particulares maestro en Word a partir de un presupuesto BC3.",
        "carpeta_salida_defecto": "salidas/Documento Nº3 PPTP",
        "salida_flag": "--salidas",
        "tiene_ejemplo": True,
        "nota_ejemplo": "Crea un presupuesto BC3 sintético de prueba con partidas de pavimentación, drenaje y señalización.",
        "campos": [
            {
                "name": "bc3",
                "label": "Presupuesto BC3 (.bc3)",
                "type": "file",
                "accept": ".bc3",
                "flag": "--bc3",
                "required": True,
            },
            {
                "name": "titulo",
                "label": "Título del proyecto",
                "type": "text",
                "flag": "--titulo",
                "default": "",
                "placeholder": "Si se omite, se lee del propio BC3",
            },
            {
                "name": "municipio",
                "label": "Municipio",
                "type": "text",
                "flag": "--municipio",
                "default": "[MUNICIPIO]",
            },
            {
                "name": "isla",
                "label": "Isla",
                "type": "text",
                "flag": "--isla",
                "default": "[ISLA]",
            },
            {
                "name": "descripcion",
                "label": "Descripción resumida de las obras (opcional)",
                "type": "textarea",
                "flag": "--descripcion",
                "default": "",
                "placeholder": "Si se omite, se construye desde los capítulos del BC3",
            },
            {
                "name": "plantilla",
                "label": "Plantilla PPTP maestra (opcional)",
                "type": "file",
                "accept": ".docx",
                "flag": "--plantilla",
                "required": False,
                "help": "Por defecto usa plantillas/Documento Nº3. PPTP_ESTANDAR.docx.",
            },
            {
                "name": "salidas",
                "label": "Carpeta de salida",
                "type": "text",
                "flag": "--salidas",
                "default": "salidas/Documento Nº3 PPTP",
            },
        ],
    },
    {
        "id": "climatologia",
        "nombre": "Climatología (Anejo 3)",
        "icono": "🌤️",
        "script": "generar_climatologia.py",
        "categoria": "Anejos",
        "descripcion": "Genera el Excel y Word del Anejo 3 de Climatología desde los 3 TXT JSON descargados de AEMET.",
        "carpeta_salida_defecto": "salidas/Anejo Climatologia",
        "salida_flag": None,
        "tiene_ejemplo": False,
        "campos": [
            {
                "name": "mensuales",
                "label": "Mensuales.txt (AEMET JSON)",
                "type": "file",
                "accept": ".txt,.json",
                "flag": "--mensuales",
                "required": False,
            },
            {
                "name": "prec_ext",
                "label": "Precipitacion extremos.txt (AEMET JSON)",
                "type": "file",
                "accept": ".txt,.json",
                "flag": "--prec-ext",
                "required": False,
            },
            {
                "name": "temp_ext",
                "label": "Temperatura extremos.txt (AEMET JSON)",
                "type": "file",
                "accept": ".txt,.json",
                "flag": "--temp-ext",
                "required": False,
            },
            {
                "name": "carpeta_datos",
                "label": "O carpeta con los 3 TXT de AEMET",
                "type": "text",
                "flag": "--carpeta-datos",
                "default": "",
                "placeholder": "Ej. entrada/climatologia",
            },
            {
                "name": "municipio",
                "label": "Municipio",
                "type": "text",
                "flag": "--municipio",
                "default": "",
                "placeholder": "Ej. Ingenio (Gran Canaria)",
            },
            {
                "name": "latitud",
                "label": "Latitud",
                "type": "text",
                "flag": "--latitud",
                "default": "",
                "placeholder": "Ej. 27° 55' 4'' N",
            },
            {
                "name": "longitud",
                "label": "Longitud",
                "type": "text",
                "flag": "--longitud",
                "default": "",
                "placeholder": "Ej. 15° 23' 43'' O",
            },
            {
                "name": "altitud",
                "label": "Altitud (m)",
                "type": "number",
                "flag": "--altitud",
                "default": "",
                "step": 1,
            },
            {
                "name": "plantilla",
                "label": "Plantilla Excel opcional",
                "type": "file",
                "accept": ".xlsx",
                "flag": "--plantilla",
                "required": False,
            },
            {
                "name": "plantilla_word",
                "label": "Plantilla Word opcional",
                "type": "file",
                "accept": ".docx",
                "flag": "--plantilla-word",
                "required": False,
            },
        ],
    },
    {
        "id": "fotografico",
        "nombre": "Anejo Fotográfico",
        "icono": "📷",
        "script": "generar_anejo_fotografico.py",
        "categoria": "Anejos",
        "descripcion": "Genera un anejo fotográfico en Word (.docx) en modo 'simple' (bloques) o 'ficha' (reportes con PK) desde Excel.",
        "carpeta_salida_defecto": "salidas/Anejo Fotografico",
        "salida_flag": None,
        "tiene_ejemplo": False,
        "campos": [
            {
                "name": "modo",
                "label": "Modo de generación",
                "type": "select",
                "flag": "--modo",
                "default": "simple",
                "required": True,
                "options": [
                    {"value": "simple", "label": "Simple (agrupado por bloques)"},
                    {"value": "ficha", "label": "Ficha (reportes con PK)"},
                ],
            },
            {
                "name": "excel",
                "label": "Excel índice de fotografías (.xlsx)",
                "type": "file",
                "accept": ".xlsx",
                "flag": "--excel",
                "required": True,
            },
            {
                "name": "carpeta_fotos",
                "label": "Carpeta local con las imágenes (opcional)",
                "type": "text",
                "flag": "--carpeta-fotos",
                "default": "",
                "placeholder": "Ej. entrada/fotos",
            },
            {
                "name": "hoja",
                "label": "Nombre de hoja Excel (opcional)",
                "type": "text",
                "flag": "--hoja",
                "default": "",
            },
            {
                "name": "titulo",
                "label": "Título del anejo",
                "type": "text",
                "flag": "--titulo",
                "default": "ANEJO FOTOGRÁFICO",
            },
            {
                "name": "fuente",
                "label": "Fuente",
                "type": "text",
                "flag": "--fuente",
                "default": "Arial",
            },
            {
                "name": "tamano",
                "label": "Tamaño de fuente (pt)",
                "type": "number",
                "flag": "--tamano",
                "default": 11.0,
                "step": 0.5,
            },
            {
                "name": "max_px",
                "label": "Resolución máx. imagen (px)",
                "type": "number",
                "flag": "--max-px",
                "default": 1800,
                "step": 100,
                "min": 400,
            },
            {
                "name": "plantilla",
                "label": "Plantilla Word opcional (.docx)",
                "type": "file",
                "accept": ".docx",
                "flag": "--plantilla",
                "required": False,
            },
        ],
    },
    {
        "id": "catalogo_senalizacion",
        "nombre": "Catálogo Señalización (Mant.)",
        "icono": "🗂️",
        "script": "construir_catalogo_senalizacion.py",
        "categoria": "Mantenimiento",
        "descripcion": "Reconstruye los catálogos offline JSON + PNG desde los PDFs normativos (8.1-IC, 8.2-IC Marcas y BOE-A-2025-12199).",
        "carpeta_salida_defecto": "catalogo_senalizacion",
        "salida_flag": None,
        "tiene_ejemplo": False,
        "campos": [
            {
                "name": "pdf_marcas",
                "label": "PDF Marcas Viales (opcional)",
                "type": "file",
                "accept": ".pdf",
                "flag": "--pdf-marcas",
                "required": False,
            },
            {
                "name": "pdf_81ic",
                "label": "PDF Norma 8.1-IC (opcional)",
                "type": "file",
                "accept": ".pdf",
                "flag": "--pdf-81ic",
                "required": False,
            },
            {
                "name": "pdf_boe",
                "label": "PDF BOE RD 465/2025 (opcional)",
                "type": "file",
                "accept": ".pdf",
                "flag": "--pdf-boe",
                "required": False,
            },
            {
                "name": "docx_respaldo",
                "label": "DOCX de respaldo (opcional)",
                "type": "file",
                "accept": ".docx",
                "flag": "--docx-respaldo",
                "required": False,
            },
        ],
    },
]

GENERADORES_MAP: Dict[str, Dict[str, Any]] = {g["id"]: g for g in GENERADORES}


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


@app.get("/generadores")
def generadores():
    return render_template(
        "generadores.html",
        active_tab="generadores",
        generadores=GENERADORES,
    )


def _es_dentro_de_salidas(ruta: Path) -> bool:
    try:
        return ruta.resolve().is_relative_to(SALIDAS_ROOT)
    except Exception:
        return False


def _snapshot_dir(carpeta: Path) -> Dict[Path, Tuple[int, int]]:
    snap: Dict[Path, Tuple[int, int]] = {}
    if not carpeta.exists():
        return snap
    for p in carpeta.rglob("*"):
        if p.is_file() and not p.name.startswith("~$"):
            try:
                st = p.stat()
                snap[p.resolve()] = (st.st_mtime_ns, st.st_size)
            except OSError:
                continue
    return snap


def _crear_bc3_ejemplo(destino: Path) -> Path:
    contenido = "\n".join([
        "~V|FIEBDC-3/2020|ANSI|",
        "~C|##||Acondicionamiento Vial Calle Ejemplo||20261201|0|",
        "~C|01#||Demolición y Movimiento de Tierras||20261201|0|",
        "~C|02#||Firmes y Pavimentos||20261201|0|",
        "~C|03#||Drenaje y Saneamiento||20261201|0|",
        "~C|04#||Señalización Vial||20261201|0|",
        "~C|P0101|m2|Demolición y levantado de pavimento asfáltico existente|8.50|20261201|0|",
        "~C|P0102|m3|Excavación en zanja para canalizaciones y drenaje|14.20|20261201|0|",
        "~C|P0201|m3|Suministro y extendido de zahorra artificial ZA-20|24.00|20261201|0|",
        "~C|P0202|m2|Riego de adherencia con emulsión bituminosa C60B|1.35|20261201|0|",
        "~C|P0203|t|Mezcla bituminosa en caliente AC16 surf 50/70|98.00|20261201|0|",
        "~C|P0301|ud|Imbornal con rejilla de fundición dúctil|310.00|20261201|0|",
        "~C|P0302|m|Colector de PVC corrugado SN8 DN315|42.50|20261201|0|",
        "~C|P0401|ud|Señal vertical reflectante R-101 sobre poste galvanizado|135.00|20261201|0|",
        "~C|P0402|m|Marca vial blanca reflectante M-1.1 pintura termoplástica|1.80|20261201|0|",
        "~D|##|01#\\1\\1\\02#\\1\\1\\03#\\1\\1\\04#\\1\\1\\|",
        "~D|01#|P0101\\1\\450\\P0102\\1\\180\\|",
        "~D|02#|P0201\\1\\120\\P0202\\1\\450\\P0203\\1\\55\\|",
        "~D|03#|P0301\\1\\6\\P0302\\1\\85\\|",
        "~D|04#|P0401\\1\\4\\P0402\\1\\220\\|",
        "~M|01#\\P0101|1\\1|450.00|\\\\1\\450\\1\\1\\|",
        "~M|01#\\P0102|1\\2|180.00|\\\\1\\180\\1\\1\\|",
    ]) + "\n"
    destino.parent.mkdir(parents=True, exist_ok=True)
    destino.write_bytes(contenido.encode("cp1252"))
    return destino


def _crear_ejemplo_drenaje(carpeta: Path) -> Tuple[Path, Path]:
    import math as _math
    import ezdxf as _ezdxf
    import openpyxl as _openpyxl

    carpeta.mkdir(parents=True, exist_ok=True)
    ruta_dxf = carpeta / "ejemplo_topografia_drenaje.dxf"
    doc = _ezdxf.new("R2010")
    msp = doc.modelspace()
    # Eje horizontal de 0 a 400 m
    msp.add_lwpolyline([(0, 100), (400, 100)], dxfattribs={"layer": "EJE"})
    # Curvas de nivel simulando una vaguada centrada en x=200
    for y in range(0, 260, 20):
        pts = []
        for x in range(0, 420, 20):
            valle = -3.0 * _math.exp(-((x - 200.0) / 80.0) ** 2)
            z = 100.0 + (y - 100.0) * 0.06 + valle
            pts.append((float(x), float(y), float(z)))
        msp.add_polyline3d(pts, dxfattribs={"layer": "CURVAS_NIVEL"})
    doc.saveas(str(ruta_dxf))

    ruta_xlsx = carpeta / "ejemplo_parametros_drenaje_5_2_IC.xlsx"
    wb = _openpyxl.Workbook()
    ws = wb.active
    ws.title = "Parametros_5_2_IC"
    ws.append(["PARÁMETROS HIDROLÓGICOS DE PARTIDA — NORMA 5.2-IC (DRENAJE SUPERFICIAL)", "", ""])
    ws.append(["Clave Script", "Descripción", "Valor"])
    filas = [
        ("archivo_dxf", "Ruta del DXF topográfico", str(ruta_dxf.resolve())),
        ("capa_eje", "Capa del eje", "EJE"),
        ("capas_topo", "Capas de curvas de nivel", "CURVAS_NIVEL"),
        ("Pd_T25", "Precipitación diaria T=25 años (mm)", 95.0),
        ("Pd_T100", "Precipitación diaria T=100 años (mm)", 125.0),
        ("Pd_T500", "Precipitación diaria T=500 años (mm)", 165.0),
        ("I1_Id", "Factor de torrencialidad I1/Id", 9.0),
        ("P0", "Umbral de escorrentía P0 (mm)", 25.0),
        ("area_min_cuenca", "Área mínima cuenca (ha)", 0.1),
    ]
    for f in filas:
        ws.append(list(f))
    wb.save(str(ruta_xlsx))
    return ruta_xlsx, ruta_dxf


@app.post("/api/generadores/upload")
def api_generadores_upload():
    modulo = (request.form.get("modulo") or "general").strip().lower()
    if modulo not in GENERADORES_MAP:
        return jsonify({"error": f"Módulo inválido: '{modulo}'"}), 400
    f = request.files.get("file")
    if not f or not f.filename:
        return jsonify({"error": "No se ha recibido ningún archivo."}), 400

    safe_mod = secure_filename(modulo) or "general"
    clean_name = _clean_upload_name(f.filename, "archivo")
    destino_dir = WEB_UPLOADS_ROOT / safe_mod
    destino_dir.mkdir(parents=True, exist_ok=True)
    dst = (destino_dir / clean_name).resolve()
    f.save(str(dst))
    return jsonify({
        "ok": True,
        "path": str(dst),
        "nombre": clean_name,
        "size": dst.stat().st_size,
    })


@app.post("/api/generadores/ejemplo/<modulo>")
def api_generadores_ejemplo(modulo: str):
    if modulo not in GENERADORES_MAP:
        return jsonify({"error": f"Módulo desconocido: '{modulo}'"}), 404

    if modulo == "senalizacion":
        dxf_candidatos = []
        for sub in ("senalizacion", "señalizacion"):
            d = REPO_ROOT / "entrada" / sub
            if d.is_dir():
                dxf_candidatos.extend(sorted(d.glob("*.dxf")))
        if not dxf_candidatos:
            return jsonify({"error": "No se encontró ningún DXF de ejemplo en entrada/señalizacion/."}), 404
        return jsonify({
            "ok": True,
            "values": {
                "dxf": str(dxf_candidatos[0].resolve()),
                "proyecto": "Mejora de Accesibilidad PMR",
                "municipio": "Ingenio",
                "tipo_via": "urbano",
                "velocidad": 30,
                "base_horizontal": "general",
                "no_reflectante": False,
            },
            "files": {
                "dxf": {
                    "nombre": dxf_candidatos[0].name,
                    "path": str(dxf_candidatos[0].resolve()),
                    "size": dxf_candidatos[0].stat().st_size,
                }
            },
            "mensaje": f"Ejemplo cargado con '{dxf_candidatos[0].name}'.",
        })

    if modulo == "plan_obra":
        bc3 = _crear_bc3_ejemplo(WEB_UPLOADS_ROOT / "plan_obra" / "ejemplo_obra.bc3")
        return jsonify({
            "ok": True,
            "values": {
                "bc3": str(bc3.resolve()),
                "meses": 4,
                "gg": 13.0,
                "bi": 6.0,
                "igic": 7.0,
                "cuadrilla": "1 encargado, 2 oficiales, 3 peones",
            },
            "files": {
                "bc3": {"nombre": bc3.name, "path": str(bc3.resolve()), "size": bc3.stat().st_size}
            },
            "mensaje": "Presupuesto BC3 sintético de ejemplo creado (4 capítulos, 4 meses).",
        })

    if modulo == "pptp":
        bc3 = _crear_bc3_ejemplo(WEB_UPLOADS_ROOT / "pptp" / "ejemplo_obra.bc3")
        return jsonify({
            "ok": True,
            "values": {
                "bc3": str(bc3.resolve()),
                "titulo": "Acondicionamiento Vial Calle Ejemplo",
                "municipio": "Ingenio",
                "isla": "Gran Canaria",
                "descripcion": "Demolición de firme existente, zahorra, mezcla bituminosa, drenaje y señalización vial.",
            },
            "files": {
                "bc3": {"nombre": bc3.name, "path": str(bc3.resolve()), "size": bc3.stat().st_size}
            },
            "mensaje": "Presupuesto BC3 sintético de ejemplo cargado para PPTP.",
        })

    if modulo == "drenaje":
        xlsx, dxf = _crear_ejemplo_drenaje(WEB_UPLOADS_ROOT / "drenaje")
        return jsonify({
            "ok": True,
            "values": {
                "excel": str(xlsx.resolve()),
                "dxf": str(dxf.resolve()),
            },
            "files": {
                "excel": {"nombre": xlsx.name, "path": str(xlsx.resolve()), "size": xlsx.stat().st_size},
                "dxf": {"nombre": dxf.name, "path": str(dxf.resolve()), "size": dxf.stat().st_size},
            },
            "mensaje": "Excel Parametros_5_2_IC y DXF topográfico sintético generados.",
        })

    return jsonify({"error": "Este módulo no dispone de ejemplo automático."}), 404


@app.post("/api/generadores/run/<modulo>")
def api_generadores_run(modulo: str):
    meta = GENERADORES_MAP.get(modulo)
    if not meta:
        return jsonify({"error": f"Módulo no encontrado: '{modulo}'"}), 404

    payload = request.get_json(silent=True) or {}
    params = payload.get("params") or {}
    script_path = (SCRIPTS_DIR / meta["script"]).resolve()
    if not script_path.is_file():
        return jsonify({"error": f"Script no encontrado: {script_path.name}"}), 500

    cmd: List[str] = [sys.executable, str(script_path)]
    positionals: List[str] = []
    salida_dir_str = meta["carpeta_salida_defecto"]

    for campo in meta["campos"]:
        name = campo["name"]
        ctype = campo["type"]
        flag = campo.get("flag")
        raw_val = params.get(name)

        if name == "salidas" or name == "salida":
            if raw_val and str(raw_val).strip():
                salida_dir_str = str(raw_val).strip()

        if ctype == "checkbox":
            if bool(raw_val) and flag:
                cmd.append(flag)
            continue

        val_str = "" if raw_val is None else str(raw_val).strip()
        if not val_str:
            if campo.get("required"):
                return jsonify({"error": f"El campo '{campo['label']}' es obligatorio."}), 400
            continue

        if ctype == "file":
            p_file = Path(val_str)
            if not p_file.is_absolute():
                p_file = (REPO_ROOT / p_file).resolve()
            if not p_file.is_file():
                return jsonify({"error": f"Archivo no encontrado para '{campo['label']}': {val_str}"}), 400
            val_str = str(p_file)

        if campo.get("positional"):
            positionals.append(val_str)
        elif flag:
            cmd.extend([flag, val_str])

    cmd.extend(positionals)

    salida_dir = Path(salida_dir_str)
    if not salida_dir.is_absolute():
        salida_dir = (REPO_ROOT / salida_dir).resolve()
    else:
        salida_dir = salida_dir.resolve()
    salida_dir.mkdir(parents=True, exist_ok=True)

    before_snap = _snapshot_dir(salida_dir)

    env = os.environ.copy()
    env["PYTHONUTF8"] = "1"
    env["PYTHONIOENCODING"] = "utf-8"
    mpl_tmp = Path(tempfile.gettempdir()) / "ing_vial_mpl_cache"
    mpl_tmp.mkdir(parents=True, exist_ok=True)
    env.setdefault("MPLCONFIGDIR", str(mpl_tmp))

    t0 = time.monotonic()
    try:
        proc = subprocess.run(
            cmd,
            cwd=str(REPO_ROOT),
            env=env,
            stdin=subprocess.DEVNULL,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=300,
        )
        duracion = round(time.monotonic() - t0, 2)
    except subprocess.TimeoutExpired:
        return jsonify({
            "ok": False,
            "returncode": -1,
            "modulo": modulo,
            "comando": " ".join(cmd),
            "stdout": "",
            "stderr": "Tiempo de espera agotado (300 s) al ejecutar el script.",
            "duracion_s": 300.0,
            "carpeta_salida": str(salida_dir),
            "archivos": [],
        }), 504
    except Exception as exc:
        return jsonify({
            "ok": False,
            "returncode": -1,
            "modulo": modulo,
            "comando": " ".join(cmd),
            "stdout": "",
            "stderr": f"Error lanzando subproceso: {exc}",
            "duracion_s": round(time.monotonic() - t0, 2),
            "carpeta_salida": str(salida_dir),
            "archivos": [],
        }), 500

    after_snap = _snapshot_dir(salida_dir)
    archivos_nuevos: List[Dict[str, Any]] = []
    for fpath, meta_stat in after_snap.items():
        if before_snap.get(fpath) != meta_stat:
            ext = fpath.suffix.lower()
            en_salidas = _es_dentro_de_salidas(fpath)
            archivos_nuevos.append({
                "nombre": fpath.name,
                "ruta": str(fpath),
                "ext": ext,
                "tamano": meta_stat[1],
                "descargable": en_salidas,
                "enviable_empaquetador": en_salidas and ext in (".docx", ".pdf"),
            })
    archivos_nuevos.sort(key=lambda a: (0 if a["ext"] in (".docx", ".xlsx", ".pdf") else 1, a["nombre"].lower()))

    return jsonify({
        "ok": proc.returncode == 0,
        "returncode": proc.returncode,
        "modulo": modulo,
        "comando": " ".join(Path(c).name if i == 0 else c for i, c in enumerate(cmd)),
        "stdout": proc.stdout or "",
        "stderr": proc.stderr or "",
        "duracion_s": duracion,
        "carpeta_salida": str(salida_dir),
        "archivos": archivos_nuevos,
    })


@app.get("/api/generadores/descargar")
def api_generadores_descargar():
    raw_path = request.args.get("path", "")
    if not raw_path:
        return jsonify({"error": "Falta parámetro path"}), 400
    try:
        target = Path(raw_path).resolve()
    except Exception:
        return jsonify({"error": "Ruta inválida"}), 400
    if not _es_dentro_de_salidas(target):
        return jsonify({"error": "Acceso denegado: solo se permiten descargas dentro de salidas/."}), 403
    if not target.is_file():
        return jsonify({"error": "Archivo no encontrado"}), 404
    return send_file(str(target), as_attachment=True)


@app.post("/api/generadores/enviar_empaquetador")
def api_generadores_enviar_empaquetador():
    data = request.get_json(silent=True) or {}
    raw_path = (data.get("path") or "").strip()
    if not raw_path:
        return jsonify({"error": "Falta la ruta del archivo."}), 400
    try:
        src = Path(raw_path).resolve()
    except Exception:
        return jsonify({"error": "Ruta inválida."}), 400
    if not _es_dentro_de_salidas(src):
        return jsonify({"error": "Acceso denegado: solo se admiten archivos dentro de salidas/."}), 403
    if not src.is_file():
        return jsonify({"error": "El archivo ya no existe en disco."}), 404
    if src.suffix.lower() not in (".docx", ".pdf"):
        return jsonify({"error": "Solo se pueden enviar archivos .docx o .pdf al Empaquetador."}), 400

    dst_dir = (REPO_ROOT / DEFAULT_ENTRADA).resolve()
    dst_dir.mkdir(parents=True, exist_ok=True)
    dst = dst_dir / src.name
    shutil.copy2(str(src), str(dst))
    return jsonify({
        "ok": True,
        "nombre": src.name,
        "destino": str(dst),
        "carpeta_entrada": DEFAULT_ENTRADA,
    })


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
