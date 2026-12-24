#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Genera el Anejo 8 de Señalización (Word) y sus mediciones (Excel) desde un DXF.

Flujo completo 100% offline:
  1. Lee un plano `.dxf` en `entrada/senalizacion/` (o `entrada/señalizacion/`)
     con `ezdxf` y extrae señales verticales (`P-`, `R-`, `S-`, `S-17-PMR`,
     `S-PMR-UNE41501`), marcas viales (`M-`) y elementos de balizamiento
     (`C05C*` o palabras clave) desde `TEXT`, `MTEXT`, `ATTRIB` y bloques `INSERT`.
  2. Suma automáticamente longitudes (`m`) y áreas (`m²`) en las capas del DXF
     dedicadas a códigos de marcas lineales/superficiales.
  3. Reconstruye `plantillas/Anejo 8. Señalización_RB.docx` actualizando
     normativa (8.2-IC marzo 2020, 8.1-IC, RD 465/2025), velocidad máxima,
     municipio, parámetros por tipo de vía, nombre del proyecto en ROJO y
     apartados dinámicos 2.2 y 3.3, activando `<w:updateFields w:val="true"/>`.
  4. Cruza automáticamente cada elemento con `plantillas/BASE DE SENALIZACION.xlsx`
     (CIECBC3_2026 General y Viales) y genera `Mediciones_Senalizacion_<PROYECTO>.xlsx`
     con pestañas `Señalización Vertical`, `Señalización Horizontal`,
     `Balizamiento` (si procede), `Resumen Presupuesto` (con `=SUMIF(...)`) y
     `Revisión e Incidencias`.
"""

from __future__ import annotations

import argparse
import json
import math
import re
import sys
import unicodedata
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import ezdxf
from ezdxf import path as ezpath
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from docx.text.paragraph import Paragraph
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from PIL import Image


# ==============================================================================
# CONFIGURACIÓN Y RUTAS
# ==============================================================================
BASE_DIR = Path(__file__).resolve().parent.parent
PLANTILLA_WORD_DEF = BASE_DIR / "plantillas" / "Anejo 8. Señalización_RB.docx"
BASE_PRESUPUESTO_DEF = BASE_DIR / "plantillas" / "BASE DE SENALIZACION.xlsx"
DIR_ENTRADA_CANDIDATOS = [
    BASE_DIR / "entrada" / "senalizacion",
    BASE_DIR / "entrada" / "señalizacion",
]
DIR_SALIDA = BASE_DIR / "salidas" / "Anejo Senalizacion"
JSON_MARCAS = BASE_DIR / "catalogo_senalizacion" / "catalogo_marcas_8_2_ic.json"
JSON_VERTICAL = BASE_DIR / "catalogo_senalizacion" / "catalogo_vertical_rd465_8_1_ic.json"

MARCADOR_PROYECTO_DEF = "[NOMBRE DEL PROYECTO]"
COLOR_ROJO_PROYECTO = RGBColor(0xFF, 0x00, 0x00)

# Expresiones regulares para detección de códigos
RE_MARCA = re.compile(r"(?<![A-Za-z0-9])M\s*[-–—]?\s*(\d+)\s*\.\s*(\d+)\s*\.?\s*([a-zA-Z])?(?![A-Za-z0-9])")
RE_VERTICAL = re.compile(
    r"(?<![A-Za-z0-9])("
    r"S\s*[-–—]\s*PMR\s*[-–—]\s*UNE\s*41501"
    r"|S\s*[-–—]\s*17\s*[-–—]\s*PMR"
    r"|[PRS]\s*[-–—]\s*\d+\s*\.?\s*[a-zA-Z]?"
    r")(?![A-Za-z0-9])",
    re.IGNORECASE,
)
RE_BALIZAMIENTO_COD = re.compile(r"(?<![A-Za-z0-9])(C05C(?:AAA|AAB|ABA|AC)\d{2,4})(?![A-Za-z0-9])", re.IGNORECASE)
RE_ORIENTACION_COD = re.compile(r"(?<![A-Za-z0-9])(C05B(?:AF|BA|BB)\d{4})(?![A-Za-z0-9])", re.IGNORECASE)

PATRONES_BALIZAMIENTO_TEXTO = [
    (re.compile(r"\bhito(?:s)?\s+de\s+arista\b", re.IGNORECASE), "C05CAAA0010", "Hito de arista"),
    (re.compile(r"\bhito(?:s)?\s+de\s+v[ée]rtice\b", re.IGNORECASE), "C05CAAB0010", "Hito de vértice"),
    (re.compile(r"\bbaliza(?:s)?\s+cil[íi]ndrica(?:s)?\b", re.IGNORECASE), "C05CABA0020", "Baliza cilíndrica"),
    (re.compile(r"\bcaptafaro(?:s)?\b", re.IGNORECASE), "C05CAC0010", "Captafaro"),
]

# Orden y etiquetas de grupos para el Anejo Word
ORDEN_GRUPOS_MARCAS = [
    ("longitudinales", "Las marcas viales longitudinales utilizadas se ajustan a los siguientes tipos:"),
    ("transversales", "Las marcas viales transversales utilizadas se ajustan a los siguientes tipos:"),
    ("flechas", "Las marcas viales tipo flechas utilizadas se ajustan a los siguientes casos:"),
    ("cebreados", "Las marcas viales tipo cebreado utilizadas se ajustan a los siguientes tipos:"),
    ("inscripciones", "Las marcas viales tipo inscripciones utilizadas se ajustan a los siguientes tipos:"),
    ("otras", "Otras marcas viales utilizadas se ajustan a los siguientes tipos:"),
]

ETIQUETAS_GRUPO_MARCA = {
    "longitudinales": "Marcas longitudinales",
    "transversales": "Marcas transversales",
    "flechas": "Flechas",
    "cebreados": "Cebreados",
    "inscripciones": "Inscripciones",
    "otras": "Otras marcas",
}

ORDEN_GRUPOS_VERTICAL = [
    (
        "peligro",
        "SEÑALES DE ADVERTENCIA DE PELIGRO",
        "Las señales de advertencia de peligro tienen por objeto indicar a los usuarios de la vía la proximidad y la naturaleza de un peligro difícil de ser percibido a tiempo, con objeto de que se cumplan las normas de comportamiento que, en cada caso, sean procedentes.",
        "Señales de advertencia de peligro.",
    ),
    (
        "reglamentacion",
        "SEÑALES DE REGLAMENTACIÓN",
        "Las señales de reglamentación tienen por objeto indicar a los usuarios las obligaciones, limitaciones o prohibiciones especiales que deben observarse en la vía, conforme al Reglamento General de Circulación y al Real Decreto 465/2025.",
        "Señales de reglamentación.",
    ),
    (
        "indicacion",
        "SEÑALES DE INDICACIÓN",
        "Las señales de indicación tienen por objeto facilitar al usuario de las vías ciertas indicaciones que pueden serle de utilidad durante la circulación.",
        "Señales de indicación.",
    ),
]

ETIQUETAS_GRUPO_VERTICAL = {
    "peligro": "Advertencia de peligro",
    "reglamentacion": "Reglamentación",
    "indicacion": "Indicación",
}


# ==============================================================================
# TABLAS DE MAPEO CIECBC3_2026
# ==============================================================================
MAPA_VERTICAL_VIALES = {
    "triangular": {
        (700, "RA1"): "C05BAA0010", (700, "RA2"): "C05BAA0020", (700, "RA3"): "C05BAA0030",
        (900, "RA1"): "C05BAA0040", (900, "RA2"): "C05BAA0050", (900, "RA3"): "C05BAA0060",
        (1350, "RA1"): "C05BAA0070", (1350, "RA2"): "C05BAA0080", (1350, "RA3"): "C05BAA0090",
        (1750, "RA1"): "C05BAA0100", (1750, "RA2"): "C05BAA0110", (1750, "RA3"): "C05BAA0120",
    },
    "circular": {
        (600, "RA1"): "C05BAB0010", (600, "RA2"): "C05BAB0020", (600, "RA3"): "C05BAB0030",
        (900, "RA1"): "C05BAB0040", (900, "RA2"): "C05BAB0050", (900, "RA3"): "C05BAB0060",
        (1200, "RA1"): "C05BAB0070", (1200, "RA2"): "C05BAB0080", (1200, "RA3"): "C05BAB0090",
    },
    "cuadrada": {
        (400, "RA1"): "C05BAC0010", (400, "RA2"): "C05BAC0020", (400, "RA3"): "C05BAC0030",
        (600, "RA1"): "C05BAC0040", (600, "RA2"): "C05BAC0050", (600, "RA3"): "C05BAC0060",
        (900, "RA1"): "C05BAC0070", (900, "RA2"): "C05BAC0080", (900, "RA3"): "C05BAC0090",
        (1200, "RA1"): "C05BAC0100", (1200, "RA2"): "C05BAC0110", (1200, "RA3"): "C05BAC0120",
    },
    "rectangular": {
        (600, "RA1"): "C05BAD0010", (600, "RA2"): "C05BAD0020", (600, "RA3"): "C05BAD0030",
        (900, "RA1"): "C05BAD0040", (900, "RA2"): "C05BAD0050", (900, "RA3"): "C05BAD0060",
        (1200, "RA1"): "C05BAD0070", (1200, "RA2"): "C05BAD0080", (1200, "RA3"): "C05BAD0090",
        (1350, "RA1"): "C05BAD0100", (1350, "RA2"): "C05BAD0110", (1350, "RA3"): "C05BAD0120",
        (1750, "RA1"): "C05BAD0130", (1750, "RA2"): "C05BAD0140", (1750, "RA3"): "C05BAD0150",
    },
    "octogonal": {
        (600, "RA1"): "C05BAE0010", (600, "RA2"): "C05BAE0020", (600, "RA3"): "C05BAE0030",
        (900, "RA1"): "C05BAE0040", (900, "RA2"): "C05BAE0050", (900, "RA3"): "C05BAE0060",
    },
}

DIMENSION_POR_TIPO_VIA = {
    "urbano": {"triangular": 900, "circular": 600, "cuadrada": 600, "rectangular": 900, "octogonal": 600},
    "travesia": {"triangular": 900, "circular": 600, "cuadrada": 600, "rectangular": 900, "octogonal": 600},
    "convencional": {"triangular": 1350, "circular": 900, "cuadrada": 900, "rectangular": 1350, "octogonal": 900},
    "autovia": {"triangular": 1750, "circular": 1200, "cuadrada": 1200, "rectangular": 1750, "octogonal": 900},
}

MAPA_LINEAS_VIALES = {
    0.10: "C05A0010",
    0.15: "C05A0020",
    0.20: "C05A0030",
    0.30: "C05A0040",
    0.40: "C05A0050",
    0.50: "C05A0060",
}

MAPA_LINEAS_GENERAL_REFL = {
    0.10: "D29IA0070",
    0.15: "D29IA0080",
    0.20: "D29IA0090",
    0.30: "D29IA0100",
    0.40: "D29IA0110",
    0.50: "D29IA0120",
}

MAPA_LINEAS_GENERAL_NOREFL = {
    0.10: "D29IA0010",
    0.15: "D29IA0020",
    0.20: "D29IA0030",
    0.30: "D29IA0040",
    0.40: "D29IA0050",
    0.50: "D29IA0060",
}


# ==============================================================================
# NORMALIZACIÓN Y UTILIDADES
# ==============================================================================
def normalizar_codigo_marca(raw_match: Tuple[str, str, Optional[str]]) -> str:
    n1, n2, suf = raw_match
    s = suf.lower() if suf else ""
    return f"M-{int(n1)}.{int(n2)}{s}"


def normalizar_codigo_vertical(raw_text: str) -> str:
    s_clean = re.sub(r"\s+", "", raw_text).replace("–", "-").replace("—", "-")
    su = s_clean.upper()
    if su == "S-17-PMR":
        return "S-17-PMR"
    if su == "S-PMR-UNE41501":
        return "S-PMR-UNE41501"
    m = re.match(r"^([PRS])-(\d+)\.?([A-Z])?$", su)
    if not m:
        return s_clean
    pref, num, suf = m.group(1), m.group(2), m.group(3)
    return f"{pref}-{int(num)}{(suf or '').lower()}"


def es_marca_lineal_o_superficial(codigo: str) -> bool:
    """Devuelve True si la marca requiere medición de longitud (m) o área (m²)."""
    if codigo.startswith(("M-1.", "M-2.", "M-3.")):
        return True
    if codigo in {"M-4.1", "M-4.2", "M-4.3", "M-4.4"}:
        return True
    if codigo.startswith(("M-7.1", "M-7.2", "M-7.3")):
        return True
    if codigo in {"M-7.7", "M-7.8", "M-7.9", "M-7.10", "M-7.11"}:
        return True
    return False


def slug_archivo(texto: str) -> str:
    """Convierte un nombre de proyecto en sufijo seguro para nombres de archivo."""
    norm = unicodedata.normalize("NFKD", texto).encode("ascii", "ignore").decode("ascii")
    norm = re.sub(r"[^A-Za-z0-9]+", "_", norm).strip("_")
    return norm or "Proyecto"


def _clave_orden_codigo(codigo: str) -> Tuple[str, int, int, str]:
    m = re.match(r"^([A-Z]+)-(\d+)(?:\.(\d+))?([a-zA-Z0-9-]*)$", codigo)
    if not m:
        return (codigo, 9999, 9999, "")
    return (m.group(1), int(m.group(2)), int(m.group(3) or 0), m.group(4) or "")


def _normalizar_nombre_capa(nombre: str) -> str:
    return nombre.upper().replace("_", "-").replace(" ", "")


def _capa_contiene_codigo(capa: str, codigo: str) -> bool:
    capa_u = _normalizar_nombre_capa(capa)
    cod_u = codigo.upper()
    patrones = [re.escape(cod_u), re.escape(cod_u.replace("-", ""))]
    for pat in patrones:
        if re.search(rf"(?<![A-Z0-9]){pat}(?![A-Z0-9.])", capa_u):
            return True
    return False


def _fmt_num_es(valor: float, decimales: int = 2) -> str:
    return f"{float(valor):.{decimales}f}".replace(".", ",")


def autodetectar_dxf() -> Optional[Path]:
    encontrados: List[Path] = []
    vistos = set()
    for carpeta in DIR_ENTRADA_CANDIDATOS:
        if carpeta.exists():
            for p in sorted(carpeta.glob("*.dxf")):
                rp = p.resolve()
                if rp not in vistos:
                    vistos.add(rp)
                    encontrados.append(p)
    if len(encontrados) == 1:
        return encontrados[0]
    if len(encontrados) > 1:
        print(
            "ERROR: Se encontraron varios archivos DXF. Indica uno explícitamente con --dxf:\n"
            + "\n".join(f"  - {p}" for p in encontrados),
            file=sys.stderr,
        )
    else:
        print(
            "ERROR: No se encontró ningún archivo .dxf en entrada/senalizacion/ (ni entrada/señalizacion/).",
            file=sys.stderr,
        )
    return None


# ==============================================================================
# LECTURA DE BASE DE PRESUPUESTO CIECBC3_2026
# ==============================================================================
def cargar_base_presupuesto(ruta_excel: Path) -> Dict[str, Dict[str, str]]:
    """Lee `plantillas/BASE DE SENALIZACION.xlsx` limpiando espacios en nombres de hoja."""
    if not ruta_excel.exists():
        print(f"AVISO: No se encontró la base de presupuesto {ruta_excel}.", file=sys.stderr)
        return {}

    wb = load_workbook(str(ruta_excel), data_only=True)
    partidas: Dict[str, Dict[str, str]] = {}

    for sheet_raw in wb.sheetnames:
        sheet_key = sheet_raw.strip().lower()
        ws = wb[sheet_raw]
        base_actual = "CIECBC3 Viales"
        for row in ws.iter_rows(values_only=True):
            c0 = str(row[0]).strip() if len(row) > 0 and row[0] is not None else ""
            c1 = str(row[1]).strip() if len(row) > 1 and row[1] is not None else ""
            c2 = str(row[2]).strip() if len(row) > 2 and row[2] is not None else ""

            if not c0 and c1:
                cu = c1.upper()
                if "GENERAL" in cu:
                    base_actual = "CIECBC3 General"
                elif "VIALES" in cu:
                    base_actual = "CIECBC3 Viales"
                continue

            if c0 and c1:
                partidas[c0.upper()] = {
                    "codigo": c0.upper(),
                    "descripcion": c1,
                    "unidad": c2 or "ud",
                    "base": base_actual,
                    "hoja": sheet_key,
                }
    return partidas


def _buscar_partida(base_presupuesto: Dict[str, Dict[str, str]], codigo: str) -> Dict[str, str]:
    info = base_presupuesto.get(codigo.upper())
    if info:
        return info
    return {
        "codigo": codigo.upper(),
        "descripcion": "Partida no encontrada en BASE DE SENALIZACION.xlsx",
        "unidad": "—",
        "base": "—",
        "hoja": "",
    }


def asignar_partida_vertical(
    codigo_senal: str,
    forma: str,
    tipo_via: str,
    clase_retro: str,
    base_presupuesto: Dict[str, Dict[str, str]],
    no_reflectante: bool = False,
) -> Tuple[Dict[str, str], str]:
    """Asigna el código CIECBC3_2026 correspondiente a una señal vertical o cartel."""
    cu = codigo_senal.upper()
    nota = ""

    # Códigos explícitos de flecha de orientación, panel direccional o cartel de lamas
    if cu.startswith(("C05BAF", "C05BBA", "C05BBB")):
        return _buscar_partida(base_presupuesto, cu), ""

    forma_key = (forma or "cuadrada").lower()
    if cu == "R-1":
        forma_key = "triangular"
    elif cu == "R-2":
        forma_key = "octogonal"

    dim_objetivo = DIMENSION_POR_TIPO_VIA.get(tipo_via, DIMENSION_POR_TIPO_VIA["urbano"]).get(forma_key, 600)

    # Prioridad 1: CIECBC3 General (coincidiendo forma, dimensión y condición reflectante/no reflexiva).
    # En General solo existen partidas no reflexivas: D29IB0010 (D=600), D29IB0020 (triang. 700), D29IB0030 (cuadr. 600).
    if no_reflectante:
        mapa_general_nr = {
            ("circular", 600): "D29IB0010",
            ("triangular", 700): "D29IB0020",
            ("cuadrada", 600): "D29IB0030",
        }
        cod_gen = mapa_general_nr.get((forma_key, dim_objetivo))
        if cod_gen and cod_gen in base_presupuesto:
            return _buscar_partida(base_presupuesto, cod_gen), "Señal no reflexiva (CIECBC3 General)."
        nota = "Sin equivalente no reflexivo exacto en CIECBC3 General; asignada desde CIECBC3 Viales."

    # Prioridad 2 (respaldo): CIECBC3 Viales (C05B*)
    ra_key = clase_retro.upper() if clase_retro.upper() in ("RA1", "RA2", "RA3") else "RA2"

    tabla_forma = MAPA_VERTICAL_VIALES.get(forma_key, MAPA_VERTICAL_VIALES["cuadrada"])
    cod_pres = tabla_forma.get((dim_objetivo, ra_key))
    if not cod_pres:
        # Fallback por dimensión más próxima
        candidatos = sorted({d for d, _ in tabla_forma.keys()})
        dim_alt = min(candidatos, key=lambda d: abs(d - dim_objetivo))
        cod_pres = tabla_forma.get((dim_alt, ra_key)) or tabla_forma.get((dim_alt, "RA2"))
        nota_dim = f"Asignada dimensión más próxima disponible en base ({dim_alt} mm)."
        nota = f"{nota} {nota_dim}".strip()
    elif forma_key == "octogonal" and tipo_via == "autovia":
        nota_dim = "La base CIECBC3 incluye octogonal hasta 900 mm (verificar señal R-2 en autovía)."
        nota = f"{nota} {nota_dim}".strip()

    return _buscar_partida(base_presupuesto, cod_pres), nota


def _factor_ud_base(codigo_marca: str) -> int:
    """Factor de unidades de presupuesto por etiqueta (letras/dígitos)."""
    cu = codigo_marca.upper()
    if cu in {"M-6.3", "M-6.4"}:  # STOP (4 letras)
        return 4
    if cu in {"M-6.6", "M-6.7"}:  # Velocidad máxima (2 dígitos)
        return 2
    if cu in {"M-6.1", "M-6.2"}:  # BUS (3 letras)
        return 3
    return 1


def asignar_partida_horizontal(
    codigo_marca: str,
    anchura_m: Optional[float],
    base_presupuesto: Dict[str, Dict[str, str]],
    base_horizontal: str = "viales",
    no_reflectante: bool = False,
) -> Tuple[Dict[str, str], str]:
    """Asigna el código CIECBC3_2026 correspondiente a una marca vial."""
    cu = codigo_marca.upper()
    nota = ""

    # Cebreados e islotes (M-7.1*, M-7.2*)
    if cu.startswith(("M-7.1", "M-7.2")):
        if no_reflectante:
            return _buscar_partida(base_presupuesto, "D29IA0130"), "Pintura superficial no reflectante (alternativa Viales m: C05A0070)."
        return _buscar_partida(base_presupuesto, "D29IA0140"), "Alternativa en Viales (medición en m): C05A0070."

    # Flechas urbanas (M-5.2*)
    if cu == "M-5.2A":
        cod = "D29IA0150" if no_reflectante else "D29IA0160"
        return _buscar_partida(base_presupuesto, cod), nota
    if cu in {"M-5.2B", "M-5.2C"}:
        cod = "D29IA0170" if no_reflectante else "D29IA0180"
        return _buscar_partida(base_presupuesto, cod), nota
    if cu in {"M-5.2D", "M-5.2E", "M-5.2F", "M-5.2G"}:
        cod = "D29IA0190" if no_reflectante else "D29IA0200"
        if cu in {"M-5.2F", "M-5.2G"}:
            nota = "Alternativa: si se mide por superficie (m²), usar D29IA0140."
        return _buscar_partida(base_presupuesto, cod), nota

    # Triángulo Ceda el Paso (M-6.5)
    if cu == "M-6.5":
        cod = "D29IA0250" if no_reflectante else "D29IA0260"
        return _buscar_partida(base_presupuesto, cod), nota

    # Símbolo PMR (M-6.8)
    if cu == "M-6.8":
        return _buscar_partida(base_presupuesto, "D29IA0270"), nota

    # Inscripciones (M-6.*)
    if cu in {"M-6.2", "M-6.4", "M-6.7", "M-6.14"}:
        cod = "D29IA0210" if no_reflectante else "D29IA0220"
        nota = "Multiplicar por el n.º de letras/dígitos de la inscripción (ej.: STOP = 4 letras; 30 = 2 dígitos)."
        return _buscar_partida(base_presupuesto, cod), nota
    if cu in {"M-6.1", "M-6.3", "M-6.6", "M-6.13"}:
        cod = "D29IA0230" if no_reflectante else "D29IA0240"
        nota = "Multiplicar por el n.º de letras/dígitos de la inscripción (h=4,00 m)."
        return _buscar_partida(base_presupuesto, cod), nota

    # Líneas longitudinales/transversales, paso de peatones y estacionamiento por anchura:
    # Prioridad 1: CIECBC3 General (D29IA*); respaldo: CIECBC3 Viales (C05A*)
    es_linea = (
        cu.startswith(("M-1.", "M-2.", "M-3."))
        or cu in {"M-4.1", "M-4.2", "M-4.3", "M-7.7", "M-7.8"}
        or cu.startswith("M-7.3")
    )
    if es_linea:
        a = round(float(anchura_m), 2) if anchura_m is not None else 0.10
        if no_reflectante:
            mapa_prim, mapa_resp = MAPA_LINEAS_GENERAL_NOREFL, MAPA_LINEAS_VIALES
        elif base_horizontal == "viales":
            mapa_prim, mapa_resp = MAPA_LINEAS_VIALES, MAPA_LINEAS_GENERAL_REFL
        else:
            mapa_prim, mapa_resp = MAPA_LINEAS_GENERAL_REFL, MAPA_LINEAS_VIALES

        anchura_key = min(mapa_prim.keys(), key=lambda k: abs(k - a))
        cod_sel = mapa_prim.get(anchura_key)
        if not cod_sel or cod_sel not in base_presupuesto:
            cod_sel = mapa_resp.get(anchura_key, cod_sel)
            nota = "Sin partida equivalente en base prioritaria; asignada desde base de respaldo."
        elif abs(anchura_key - a) > 0.01:
            nota = f"Anchura de marca ({_fmt_num_es(a)} m) aproximada a {_fmt_num_es(anchura_key)} m en base CIECBC3."

        if cu == "M-4.3":
            alt_txt = "Alternativa en Viales (m): C05A0060; alternativa por superficie (m²): D29IA0140." if cod_sel.startswith("D29IA") else "Partida lineal por banda de 0,50 m (alternativa en General m: D29IA0120; m²: D29IA0140)."
            nota = f"{nota} {alt_txt}".strip()
        return _buscar_partida(base_presupuesto, cod_sel), nota

    # Resto de marcas puntuales / superficiales
    cod_def = "D29IA0130" if no_reflectante else "D29IA0140"
    nota = "Asignación genérica por superficie (m²); confirmar partida específica en Presto."
    return _buscar_partida(base_presupuesto, cod_def), nota


# ==============================================================================
# A) LECTURA DEL PLANO DXF CON EZDXF
# ==============================================================================
def _longitud_entidad(ent: Any) -> float:
    et = ent.dxftype()
    try:
        if et == "LINE":
            return float((ent.dxf.end - ent.dxf.start).magnitude)
        if et == "ARC":
            r = float(ent.dxf.radius)
            ang = (float(ent.dxf.end_angle) - float(ent.dxf.start_angle)) % 360.0
            return r * math.radians(ang)
        if et in ("LWPOLYLINE", "POLYLINE"):
            p = ezpath.make_path(ent)
            pts = list(p.flattening(distance=0.05))
            if len(pts) < 2:
                return 0.0
            return float(sum((pts[i + 1] - pts[i]).magnitude for i in range(len(pts) - 1)))
    except Exception:
        return 0.0
    return 0.0


def _area_poligono(pts: List[Tuple[float, float]]) -> float:
    n = len(pts)
    if n < 3:
        return 0.0
    return abs(sum(pts[i][0] * pts[(i + 1) % n][1] - pts[(i + 1) % n][0] * pts[i][1] for i in range(n))) * 0.5


def _area_entidad(ent: Any) -> float:
    et = ent.dxftype()
    try:
        if et in ("LWPOLYLINE", "POLYLINE"):
            cerrada = bool(getattr(ent, "is_closed", False) or getattr(ent, "closed", False))
            if not cerrada:
                return 0.0
            p = ezpath.make_path(ent)
            pts = [(float(v.x), float(v.y)) for v in p.flattening(distance=0.05)]
            return _area_poligono(pts)
        if et == "HATCH":
            area_total = 0.0
            for bpath in ent.paths:
                try:
                    p = ezpath.from_hatch_boundary_path(bpath)
                    pts = [(float(v.x), float(v.y)) for v in p.flattening(distance=0.05)]
                    a = _area_poligono(pts)
                    if getattr(bpath, "path_type_flags", 0) & 2:
                        area_total -= a
                    else:
                        area_total += a
                except Exception:
                    continue
            return max(0.0, area_total)
    except Exception:
        return 0.0
    return 0.0


def analizar_dxf(ruta_dxf: Path) -> Dict[str, Any]:
    """Lee el modelspace del DXF y extrae señalización vertical, horizontal y balizamiento."""
    doc = ezdxf.readfile(str(ruta_dxf))
    msp = doc.modelspace()

    verticales: Counter[str] = Counter()
    marcas_etiquetas: Counter[str] = Counter()
    balizamiento: Counter[Tuple[str, str]] = Counter()  # (codigo_ciecbc3, descripcion_dxf)
    origen_vertical: Dict[str, Counter[str]] = defaultdict(Counter)
    origen_marca: Dict[str, Counter[str]] = defaultdict(Counter)

    capas_info: Dict[str, Dict[str, Any]] = defaultdict(
        lambda: {"entidades": 0, "tipos": Counter(), "long_m": 0.0, "area_m2": 0.0}
    )
    entidades_por_capa: Dict[str, List[Any]] = defaultdict(list)

    def _procesar_texto(txt: str, capa: str, fuente: str) -> None:
        if not txt:
            return
        for m in RE_MARCA.findall(txt):
            cod = normalizar_codigo_marca(m)
            marcas_etiquetas[cod] += 1
            origen_marca[cod][f"{fuente} ({capa})"] += 1
        for m in RE_VERTICAL.findall(txt):
            cod = normalizar_codigo_vertical(m)
            verticales[cod] += 1
            origen_vertical[cod][f"{fuente} ({capa})"] += 1
        for m in RE_ORIENTACION_COD.findall(txt):
            cod = m.upper()
            verticales[cod] += 1
            origen_vertical[cod][f"{fuente} ({capa})"] += 1
        bal_found = False
        for m in RE_BALIZAMIENTO_COD.findall(txt):
            cod = m.upper()
            balizamiento[(cod, f"{txt.strip()[:45]} ({capa})")] += 1
            bal_found = True
        if not bal_found:
            for pat, cod_def, etiq in PATRONES_BALIZAMIENTO_TEXTO:
                if pat.search(txt):
                    balizamiento[(cod_def, etiq)] += 1
                    break

    for ent in msp:
        et = ent.dxftype()
        capa = ent.dxf.layer
        capas_info[capa]["entidades"] += 1
        capas_info[capa]["tipos"][et] += 1
        entidades_por_capa[capa].append(ent)

        if et == "TEXT":
            _procesar_texto(ent.dxf.text or "", capa, "TEXT")
        elif et == "MTEXT":
            try:
                txt = ent.plain_text()
            except Exception:
                txt = ent.text or ""
            _procesar_texto(txt, capa, "MTEXT")
        elif et == "INSERT":
            bn = ent.dxf.name or ""
            _procesar_texto(bn, capa, "INSERT")
            for att in getattr(ent, "attribs", []):
                _procesar_texto(att.dxf.text or "", capa, "ATTRIB")

    capas_todas = sorted(capas_info.keys())
    medicion_geom_marca: Dict[str, Dict[str, Any]] = {}
    codigos_lineales = sorted(
        {c for c in marcas_etiquetas if es_marca_lineal_o_superficial(c)},
        key=_clave_orden_codigo,
    )
    for capa in capas_todas:
        for m in RE_MARCA.findall(capa):
            cod = normalizar_codigo_marca(m)
            if es_marca_lineal_o_superficial(cod):
                if cod not in marcas_etiquetas:
                    marcas_etiquetas[cod] += 0
                if cod not in codigos_lineales:
                    codigos_lineales.append(cod)
    codigos_lineales.sort(key=_clave_orden_codigo)

    for cod in codigos_lineales:
        capas_match = [c for c in capas_todas if _capa_contiene_codigo(c, cod)]
        long_total = 0.0
        area_total = 0.0
        n_geom = 0
        for capa in capas_match:
            for ent in entidades_por_capa[capa]:
                et = ent.dxftype()
                if et in ("LINE", "ARC", "LWPOLYLINE", "POLYLINE"):
                    l = _longitud_entidad(ent)
                    long_total += l
                    if l > 0:
                        n_geom += 1
                if et in ("LWPOLYLINE", "POLYLINE", "HATCH"):
                    a = _area_entidad(ent)
                    area_total += a
                    if a > 0 and et == "HATCH":
                        n_geom += 1
            capas_info[capa]["long_m"] = round(long_total, 2)
            capas_info[capa]["area_m2"] = round(area_total, 2)

        medicion_geom_marca[cod] = {
            "capas": capas_match,
            "entidades_geom": n_geom,
            "longitud_m": round(long_total, 2),
            "area_m2": round(area_total, 2),
            "medida_en_cad": bool(capas_match and n_geom > 0),
        }

    resumen_capas = []
    for capa in capas_todas:
        info = capas_info[capa]
        tipos_str = ", ".join(f"{k}:{v}" for k, v in sorted(info["tipos"].items()))
        es_senal = any(k in capa.upper() for k in ("SEÑAL", "SENAL", "MARCA", "BALIZ", "M-", "R-", "S-", "P-"))
        resumen_capas.append({
            "capa": capa,
            "entidades": info["entidades"],
            "tipos": tipos_str,
            "es_senalizacion": es_senal,
        })

    bal_list = [
        {"codigo_pres": cod, "descripcion_dxf": desc_dxf, "cantidad": cant}
        for (cod, desc_dxf), cant in sorted(balizamiento.items())
    ]

    return {
        "dxf_path": str(ruta_dxf),
        "dxf_version": doc.dxfversion,
        "total_entidades": len(msp),
        "verticales": dict(sorted(verticales.items(), key=lambda kv: _clave_orden_codigo(kv[0]))),
        "marcas": dict(sorted(marcas_etiquetas.items(), key=lambda kv: _clave_orden_codigo(kv[0]))),
        "balizamiento": bal_list,
        "origen_vertical": {k: dict(v) for k, v in origen_vertical.items()},
        "origen_marca": {k: dict(v) for k, v in origen_marca.items()},
        "medicion_geom_marca": medicion_geom_marca,
        "capas": resumen_capas,
    }


# ==============================================================================
# UTILIDADES PYTHON-DOCX
# ==============================================================================
def _insertar_parrafo_antes(ref_elem: Any, doc: Document, texto: str = "", estilo: str = "Normal") -> Paragraph:
    nuevo_p = OxmlElement("w:p")
    ref_elem.addprevious(nuevo_p)
    p = Paragraph(nuevo_p, doc._body)
    if estilo in [s.name for s in doc.styles]:
        p.style = doc.styles[estilo]
    if texto:
        p.add_run(texto)
    return p


def _eliminar_elemento(elem: Any) -> None:
    parent = elem.getparent()
    if parent is not None:
        parent.remove(elem)


def _clonar_formato_run(origen: Any, destino: Any) -> None:
    """Copia propiedades tipográficas básicas del run `origen` al `destino`."""
    if origen is None:
        return
    if origen.font.name:
        destino.font.name = origen.font.name
        rPr = destino._r.get_or_add_rPr()
        rFonts = rPr.get_or_add_rFonts()
        rFonts.set(qn("w:ascii"), origen.font.name)
        rFonts.set(qn("w:hAnsi"), origen.font.name)
    if origen.font.size is not None:
        destino.font.size = origen.font.size
    if origen.bold is not None:
        destino.bold = origen.bold
    if origen.italic is not None:
        destino.italic = origen.italic


def _reemplazar_texto_parrafo(p: Paragraph, nuevo_texto: str, proyecto: Optional[str] = None) -> None:
    """Reemplaza el texto de un párrafo. Si `proyecto` aparece dentro de `nuevo_texto`,
    se inserta en un run independiente en ROJO (`RGBColor(0xFF, 0x00, 0x00)`)."""
    r_base = p.runs[0] if p.runs else None
    estilo_nombre = r_base.font.name if r_base else None
    estilo_size = r_base.font.size if r_base else None
    estilo_bold = r_base.bold if r_base else None
    estilo_italic = r_base.italic if r_base else None
    estilo_color = r_base.font.color.rgb if (r_base and r_base.font.color and r_base.font.color.rgb) else None

    for r in list(p.runs):
        p._p.remove(r._r)

    def _add(txt: str, rojo: bool = False) -> None:
        if not txt:
            return
        r = p.add_run(txt)
        if estilo_nombre:
            r.font.name = estilo_nombre
            rPr = r._r.get_or_add_rPr()
            rFonts = rPr.get_or_add_rFonts()
            rFonts.set(qn("w:ascii"), estilo_nombre)
            rFonts.set(qn("w:hAnsi"), estilo_nombre)
        if estilo_size is not None:
            r.font.size = estilo_size
        if estilo_bold is not None:
            r.bold = estilo_bold
        if estilo_italic is not None:
            r.italic = estilo_italic
        if rojo:
            r.font.color.rgb = COLOR_ROJO_PROYECTO
        elif estilo_color is not None:
            r.font.color.rgb = estilo_color

    if proyecto and proyecto in nuevo_texto:
        partes = nuevo_texto.split(proyecto)
        for idx, parte in enumerate(partes):
            _add(parte, rojo=False)
            if idx < len(partes) - 1:
                _add(proyecto, rojo=True)
    else:
        _add(nuevo_texto, rojo=False)


def _resaltar_proyecto_rojo_en_documento(doc: Document, proyecto: str) -> int:
    """Garantiza que toda aparición de `proyecto` en cualquier párrafo del documento
    esté en su propio run de color rojo."""
    if not proyecto:
        return 0
    total = 0
    for p in doc.paragraphs:
        if proyecto not in p.text:
            continue
        # Si ya está aislado exactamente en runs rojos, no tocar (evita perder imágenes inline)
        if any("blip" in r._r.xml for r in p.runs):
            continue
        ya_rojo = all(
            (r.font.color and r.font.color.rgb == COLOR_ROJO_PROYECTO)
            for r in p.runs
            if proyecto in r.text and r.text == proyecto
        )
        tiene_run_exacto = any(r.text == proyecto for r in p.runs)
        if ya_rojo and tiene_run_exacto and p.text.count(proyecto) == sum(1 for r in p.runs if r.text == proyecto):
            total += p.text.count(proyecto)
            continue
        total += p.text.count(proyecto)
        _reemplazar_texto_parrafo(p, p.text, proyecto=proyecto)
    return total


def _dimension_imagen_ajustada(ruta_img: Path, max_ancho_cm: float, max_alto_cm: float) -> Tuple[float, float]:
    with Image.open(ruta_img) as im:
        w_px, h_px = im.size
    if w_px <= 0 or h_px <= 0:
        return max_ancho_cm, max_alto_cm
    ratio = w_px / h_px
    w = max_ancho_cm
    h = w / ratio
    if h > max_alto_cm:
        h = max_alto_cm
        w = h * ratio
    return w, h


def _buscar_indice_heading(doc: Document, texto_exacto: str, estilo_prefijo: Optional[str] = None) -> Optional[int]:
    objetivo = texto_exacto.strip().upper()
    for i, p in enumerate(doc.paragraphs):
        if p.text.strip().upper() == objetivo:
            if estilo_prefijo is None or p.style.name.startswith(estilo_prefijo):
                return i
    return None


def _agregar_imagen_centrada(p: Paragraph, ruta_img: Path, max_ancho_cm: float, max_alto_cm: float) -> None:
    w_cm, _ = _dimension_imagen_ajustada(ruta_img, max_ancho_cm, max_alto_cm)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(6)
    p.add_run().add_picture(str(ruta_img), width=Cm(w_cm))


def _activar_actualizacion_campos_word(doc: Document) -> None:
    settings_el = doc.settings.element
    existente = settings_el.find(qn("w:updateFields"))
    if existente is None:
        update_el = OxmlElement("w:updateFields")
        update_el.set(qn("w:val"), "true")
        settings_el.append(update_el)
    else:
        existente.set(qn("w:val"), "true")


def _agregar_celda_borde_tabla(tabla: Any) -> None:
    for fila_idx, fila in enumerate(tabla.rows):
        for cell in fila.cells:
            for p in cell.paragraphs:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                if fila_idx == 0:
                    for r in p.runs:
                        r.bold = True


# ==============================================================================
# B) GENERACIÓN DEL ANEJO WORD
# ==============================================================================
def generar_word_anejo(
    plantilla_word: Path,
    salida_word: Path,
    datos_dxf: Dict[str, Any],
    cat_marcas: Dict[str, Any],
    cat_vertical: Dict[str, Any],
    proyecto_texto: str,
    municipio: str,
    tipo_via: str,
    velocidad: int,
) -> Dict[str, Any]:
    doc = Document(str(plantilla_word))
    params_via = cat_vertical["parametros_normativos"]["tipos_via"][tipo_via]
    dims_mm = params_via["dimensiones_mm"]
    retro = params_via["retrorreflexion"]
    marcas_db = cat_marcas["marcas"]
    senales_db = cat_vertical["senales"]

    imagenes_faltantes: List[str] = []

    for p in doc.paragraphs:
        txt = p.text.strip()
        if "en se ubiquen:" in txt:
            _reemplazar_texto_parrafo(p, txt.replace("en se ubiquen:", "en que se ubiquen:"), proyecto_texto)
        elif "Orden, de 16 de julio de 1987, por la que se aprueba la Norma 8.2- IC" in txt:
            _reemplazar_texto_parrafo(
                p,
                "Orden, de 16 de julio de 1987, por la que se aprueba la Norma 8.2-IC sobre marcas viales "
                "(BOE del 4 de agosto y 29 de septiembre de 1987), y borrador de actualización de la Norma 8.2-IC "
                "Marcas Viales (marzo de 2020) de la Dirección General de Carreteras.",
                proyecto_texto,
            )
        elif "Orden FOM 534/2014, de 20 de marzo, por la que se aprueba la Norma 8.1-" in txt:
            _reemplazar_texto_parrafo(
                p,
                "Orden FOM/534/2014, de 20 de marzo, por la que se aprueba la Norma 8.1-IC Señalización vertical, "
                "de la Instrucción de Carreteras (BOE de 5 de abril de 2014) y sus modificaciones posteriores "
                "(Orden FOM/15/2017, de 10 de febrero).",
                proyecto_texto,
            )
        elif "Real Decreto 1428/2003, de 21 de noviembre" in txt:
            _reemplazar_texto_parrafo(
                p,
                "Real Decreto 1428/2003, de 21 de noviembre, por el que se aprueba el Reglamento General de "
                "Circulación, modificado por el Real Decreto 465/2025, de 10 de junio (BOE-A-2025-12199), que "
                "actualiza el Catálogo Oficial de Señales de la Circulación y Marcas Viales recogido en su Anexo I.",
                proyecto_texto,
            )
        elif "Ordenanza municipal de tráfico, circulación y seguridad vial del Ayuntamiento de" in txt:
            _reemplazar_texto_parrafo(
                p,
                f"Ordenanza municipal de tráfico, circulación y seguridad vial del Ayuntamiento de {municipio}, "
                f"de aplicación al viario de titularidad municipal objeto de este proyecto ({proyecto_texto}).",
                proyecto_texto,
            )
        elif 'instrucción de Carreteras 8.2.-IC "Marcas viales"' in txt or '8.2.-IC "Marcas viales"' in txt:
            _reemplazar_texto_parrafo(
                p,
                "Para la disposición de las marcas viales se ha seguido la Instrucción de Carreteras Norma 8.2-IC "
                '"Marcas viales" (Orden de 16 de julio de 1987) junto con los criterios técnicos actualizados del '
                "borrador de la Norma 8.2-IC Marcas Viales (marzo de 2020) y el Real Decreto 465/2025, de 10 de junio "
                "(BOE-A-2025-12199), en lo relativo al catálogo oficial vigente.",
                proyecto_texto,
            )
        elif "considerando como velocidad máxima de referencia VM <" in txt:
            _reemplazar_texto_parrafo(
                p,
                f"El proyecto de la señalización horizontal se ha realizado considerando como velocidad máxima de "
                f"referencia VM < {velocidad} km/h, para un entorno clasificado como {params_via['etiqueta'].lower()}, "
                f"correspondiente al proyecto «{proyecto_texto}» en el término municipal de {municipio}.",
                proyecto_texto,
            )
        elif "Para la definición de las señales necesarias, así como el punto de localización de cada una de ellas" in txt:
            _reemplazar_texto_parrafo(
                p,
                "Para la definición de las señales necesarias, así como el punto de localización de cada una de ellas, "
                'se ha seguido la Norma 8.1-IC "Señalización vertical" (Orden FOM/534/2014, de 20 de marzo, y '
                "modificaciones posteriores) y el catálogo oficial actualizado por el Real Decreto 465/2025, de 10 de "
                "junio (BOE-A-2025-12199), por el que se modifica el Reglamento General de Circulación (RD 1428/2003) "
                "y su Anexo I.",
                proyecto_texto,
            )
        elif "Conforme a lo establecido en la Norma 8.1 IC." in txt and "se distinguen las siguientes señales" in txt:
            _reemplazar_texto_parrafo(
                p,
                'Conforme a lo establecido en la Norma 8.1-IC "Señalización vertical" y en el Catálogo Oficial de '
                "Señales de la Circulación y Marcas Viales actualizado por el Real Decreto 465/2025 (BOE-A-2025-12199), "
                "se distinguen las siguientes señales verticales en el ámbito del proyecto:",
                proyecto_texto,
            )
        elif "El viario objeto de este proyecto es viario urbano de nueva creación" in txt:
            _reemplazar_texto_parrafo(
                p,
                f"El viario objeto del proyecto «{proyecto_texto}» ({municipio}) se clasifica como "
                f"{params_via['etiqueta'].lower()}, por lo que las dimensiones de las señales se adoptan según "
                f"{params_via['asimilacion_8_1_ic']}.",
                proyecto_texto,
            )
        elif txt.startswith("Señales tipo “R”:") or txt.startswith('Señales tipo "R":'):
            textos_34 = params_via.get("dimensiones_texto_34", {})
            _reemplazar_texto_parrafo(
                p,
                textos_34.get("R", f"Señales tipo «R»: {dims_mm['circular']} (R-2 STOP: {dims_mm['octogonal']})."),
                proyecto_texto,
            )
        elif txt.startswith("Señales tipo “S”:") or txt.startswith('Señales tipo "S":'):
            textos_34 = params_via.get("dimensiones_texto_34", {})
            _reemplazar_texto_parrafo(
                p,
                textos_34.get("S", f"Señales tipo «S»: {dims_mm['cuadrada']} mm (rectangulares: {dims_mm['rectangular']} mm)."),
                proyecto_texto,
            )
        elif "Orden VIV/561/2010" in txt or "VIV/561/2010" in txt:
            _reemplazar_texto_parrafo(
                p,
                re.sub(r"Orden\s+VIV/561/2010", "Orden TMA/851/2021, de 23 de julio", txt),
                proyecto_texto,
            )
        elif "altura" in txt.lower() and "borde inferior de la señal" in txt.lower() and "2,20 m" in txt:
            _reemplazar_texto_parrafo(
                p,
                f"Criterio de altura libre según Norma 8.1-IC para {params_via['etiqueta'].lower()}: "
                f"{params_via['altura_libre_m']}. Distancia lateral: {params_via['distancia_lateral_m']}.",
                proyecto_texto,
            )

    if doc.tables:
        tbl = doc.tables[0]
        if len(tbl.rows) >= 3 and len(tbl.columns) >= 2:
            tbl.cell(0, 0).text = "TIPO DE SEÑAL / CARTEL"
            tbl.cell(0, 1).text = f"{params_via['etiqueta'].upper()}"
            tbl.cell(1, 0).text = "SEÑALES DE CONTENIDO FIJO"
            tbl.cell(1, 1).text = retro["senales_fijas"]
            tbl.cell(2, 0).text = "CARTELES Y PANELES COMPLEMENTARIOS"
            tbl.cell(2, 1).text = retro["carteles"]
            _agregar_celda_borde_tabla(tbl)

    grupos_vert_presentes = []
    for clave, titulo, desc_intro, etiqueta_lista in ORDEN_GRUPOS_VERTICAL:
        cods = [
            c for c in datos_dxf["verticales"]
            if senales_db.get(c, {}).get("grupo", _inferir_grupo_vertical(c)) == clave
        ]
        if cods:
            grupos_vert_presentes.append((clave, titulo, desc_intro, etiqueta_lista, cods))

    # 3. Reconstruir dinámicamente 2.2 TIPOLOGÍA DE LAS MARCAS VIALES
    idx_22 = _buscar_indice_heading(doc, "TIPOLOGÍA DE LAS MARCAS VIALES", "Heading 2")
    idx_h1_vert = _buscar_indice_heading(doc, "SEÑALIZACIÓN VERTICAL", "Heading 1")
    if idx_22 is not None and idx_h1_vert is not None and idx_h1_vert > idx_22:
        elems_borrar = [doc.paragraphs[i]._p for i in range(idx_22 + 1, idx_h1_vert)]
        for el in elems_borrar:
            _eliminar_elemento(el)
        ancla = doc.paragraphs[_buscar_indice_heading(doc, "SEÑALIZACIÓN VERTICAL", "Heading 1")]._p

        marcas_dxf = list(datos_dxf["marcas"].keys())
        if not marcas_dxf:
            _insertar_parrafo_antes(
                ancla, doc,
                "No se han detectado marcas viales codificadas (M-X.Y) en el plano DXF analizado.",
                "Normal",
            )
        else:
            for grupo_key, texto_intro in ORDEN_GRUPOS_MARCAS:
                cods_grupo = [
                    c for c in marcas_dxf
                    if marcas_db.get(c, {}).get("grupo", _inferir_grupo_marca(c)) == grupo_key
                ]
                if not cods_grupo:
                    continue
                p_intro = _insertar_parrafo_antes(ancla, doc, texto_intro, "Normal")
                p_intro.paragraph_format.space_before = Pt(8)
                p_intro.paragraph_format.space_after = Pt(4)
                p_intro.paragraph_format.keep_with_next = True

                for cod in cods_grupo:
                    info = marcas_db.get(cod)
                    if info:
                        desc = info["descripcion_normativa"]
                        geom_extra = []
                        if info.get("anchura_m"):
                            geom_extra.append(f"anchura {_fmt_num_es(info['anchura_m'], 2)} m")
                        if info.get("superficie_unitaria_m2"):
                            geom_extra.append(f"superficie unitaria {_fmt_num_es(info['superficie_unitaria_m2'], 3)} m²")
                        extra_txt = f" ({', '.join(geom_extra)})" if geom_extra else ""
                        texto_item = f"{info['nombre']} ({cod}){extra_txt}: {desc}"
                        img_rel = info.get("imagen")
                    else:
                        texto_item = f"Marca vial ({cod}): código detectado en el plano DXF sin ficha en el catálogo local 8.2-IC."
                        img_rel = None

                    p_item = _insertar_parrafo_antes(ancla, doc, texto_item, "List Paragraph")
                    p_item.paragraph_format.space_before = Pt(4)
                    p_item.paragraph_format.space_after = Pt(2)
                    p_item.paragraph_format.keep_with_next = True

                    if img_rel:
                        ruta_img = BASE_DIR / img_rel
                        if ruta_img.exists():
                            p_img = _insertar_parrafo_antes(ancla, doc, "", "Normal")
                            _agregar_imagen_centrada(p_img, ruta_img, max_ancho_cm=11.0, max_alto_cm=5.0)
                        else:
                            imagenes_faltantes.append(cod)
                    else:
                        imagenes_faltantes.append(cod)

    # 4. Reconstruir dinámicamente 3.3 DESCRIPCIÓN
    idx_33 = _buscar_indice_heading(doc, "DESCRIPCIÓN", "Heading 2")
    idx_34 = _buscar_indice_heading(doc, "CRITERIOS GENERALES", "Heading 2")
    if idx_33 is not None and idx_34 is not None and idx_34 > idx_33:
        elems_borrar = [doc.paragraphs[i]._p for i in range(idx_33 + 1, idx_34)]
        for el in elems_borrar:
            _eliminar_elemento(el)
        ancla = doc.paragraphs[_buscar_indice_heading(doc, "CRITERIOS GENERALES", "Heading 2")]._p

        p_lead = _insertar_parrafo_antes(
            ancla,
            doc,
            'Conforme a lo establecido en la Norma 8.1-IC "Señalización vertical" y al Catálogo Oficial de '
            "Señales de la Circulación actualizado por el Real Decreto 465/2025, de 10 de junio "
            "(BOE-A-2025-12199), se proyectan las siguientes tipologías de señales verticales:",
            "Normal",
        )
        p_lead.paragraph_format.space_after = Pt(4)

        if not grupos_vert_presentes:
            _insertar_parrafo_antes(
                ancla,
                doc,
                "No se han detectado señales verticales codificadas (P-, R-, S-) en el plano DXF analizado.",
                "Normal",
            )
        else:
            for _, _, _, etiqueta_lista, _ in grupos_vert_presentes:
                _insertar_parrafo_antes(ancla, doc, etiqueta_lista, "List Paragraph")

            for clave, titulo, desc_intro, _, cods_grupo in grupos_vert_presentes:
                p_h3 = _insertar_parrafo_antes(ancla, doc, titulo, "Heading 3")
                p_h3.paragraph_format.keep_with_next = True
                p_gi = _insertar_parrafo_antes(ancla, doc, desc_intro, "Normal")
                p_gi.paragraph_format.space_after = Pt(4)
                p_gi.paragraph_format.keep_with_next = True

                for cod in cods_grupo:
                    info = senales_db.get(cod)
                    cant = datos_dxf["verticales"][cod]
                    if info:
                        nombre = info.get("nombre", cod)
                        desc = info.get("descripcion_normativa", "")
                        if desc and desc.lower() != nombre.lower():
                            texto_item = f"{nombre} ({cod}) — {cant} ud: {desc}"
                        else:
                            texto_item = f"{nombre} ({cod}) — {cant} ud."
                        img_rel = info.get("imagen")
                    else:
                        texto_item = (
                            f"Señal vertical ({cod}) — {cant} ud: código detectado en el plano DXF sin ficha "
                            f"en el catálogo local RD 465/2025."
                        )
                        img_rel = None

                    p_item = _insertar_parrafo_antes(ancla, doc, texto_item, "List Paragraph")
                    p_item.paragraph_format.space_before = Pt(4)
                    p_item.paragraph_format.space_after = Pt(2)
                    p_item.paragraph_format.keep_with_next = True

                    if img_rel:
                        ruta_img = BASE_DIR / img_rel
                        if ruta_img.exists():
                            p_img = _insertar_parrafo_antes(ancla, doc, "", "Normal")
                            _agregar_imagen_centrada(p_img, ruta_img, max_ancho_cm=3.2, max_alto_cm=3.2)
                        else:
                            imagenes_faltantes.append(cod)
                    else:
                        imagenes_faltantes.append(cod)

    # 5. Actualizar entradas 3.3.x del índice estático
    toc_33_indices = [
        i for i, p in enumerate(doc.paragraphs)
        if p.style.name == "toc 4" and p.text.strip().startswith("3.3.")
    ]
    if toc_33_indices:
        elems_toc_borrar = [doc.paragraphs[i]._p for i in toc_33_indices]
        ref_elem = elems_toc_borrar[-1].getnext()
        for el in elems_toc_borrar:
            _eliminar_elemento(el)
        for n, (_, titulo, _, _, _) in enumerate(grupos_vert_presentes, start=1):
            p_toc = _insertar_parrafo_antes(ref_elem, doc, f"3.3.{n}\t{titulo}\t—", "toc 4")
            p_toc.paragraph_format.space_after = Pt(1)

    # 6. Pasada final para garantizar el nombre del proyecto en ROJO en todo el Word
    menciones_rojo = _resaltar_proyecto_rojo_en_documento(doc, proyecto_texto)

    # 7. Activar actualización automática de campos (índice y numeración) y guardar
    _activar_actualizacion_campos_word(doc)
    salida_word.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(salida_word))
    return {
        "imagenes_faltantes": sorted(set(imagenes_faltantes)),
        "menciones_proyecto_rojo": menciones_rojo,
    }


def _inferir_grupo_marca(codigo: str) -> str:
    if codigo.startswith(("M-1.", "M-2.", "M-3.")):
        return "longitudinales"
    if codigo.startswith("M-4."):
        return "transversales"
    if codigo.startswith("M-5."):
        return "flechas"
    if codigo.startswith("M-6."):
        return "inscripciones"
    if codigo.startswith(("M-7.1", "M-7.2")):
        return "cebreados"
    return "otras"


def _inferir_grupo_vertical(codigo: str) -> str:
    if codigo.startswith("P-"):
        return "peligro"
    if codigo.startswith("R-"):
        return "reglamentacion"
    return "indicacion"


# ==============================================================================
# C) GENERACIÓN DEL EXCEL DE MEDICIONES CON CIECBC3_2026
# ==============================================================================
AZUL_MARINO = "1B365D"
AZUL_SUBCAB = "D9E1F2"
GRIS_CEBRA = "F5F7FA"
GRIS_TOTAL = "E2E8F0"
COLOR_AVISO = "FFF3CD"
BORDE_COLOR = "BFBFBF"

FONT_CAB = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
FONT_TITULO = Font(name="Calibri", size=13, bold=True, color=AZUL_MARINO)
FONT_NORMAL = Font(name="Calibri", size=10, color="000000")
FONT_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_NOTA = Font(name="Calibri", size=9, italic=True, color="595959")

FILL_CAB = PatternFill(start_color=AZUL_MARINO, end_color=AZUL_MARINO, fill_type="solid")
FILL_SUB = PatternFill(start_color=AZUL_SUBCAB, end_color=AZUL_SUBCAB, fill_type="solid")
FILL_CEBRA = PatternFill(start_color=GRIS_CEBRA, end_color=GRIS_CEBRA, fill_type="solid")
FILL_TOTAL = PatternFill(start_color=GRIS_TOTAL, end_color=GRIS_TOTAL, fill_type="solid")
FILL_AVISO = PatternFill(start_color=COLOR_AVISO, end_color=COLOR_AVISO, fill_type="solid")

_thin = Side(style="thin", color=BORDE_COLOR)
_med = Side(style="medium", color=AZUL_MARINO)
BORDE_CELDA = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)
BORDE_TOTAL = Border(left=_thin, right=_thin, top=_med, bottom=_med)


def _ajustar_anchos_columnas(ws: Any, anchos_min: Dict[int, float], max_ancho: float = 54.0) -> None:
    for col_idx in range(1, ws.max_column + 1):
        ancho = anchos_min.get(col_idx, 13.0)
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=col_idx, max_col=col_idx):
            val = row[0].value
            if val is None or str(val).startswith("="):
                continue
            largo = max((len(line) for line in str(val).splitlines()), default=0)
            ancho = max(ancho, min(max_ancho, largo + 3))
        ws.column_dimensions[get_column_letter(col_idx)].width = ancho


def _estilizar_cabecera_tabla(ws: Any, fila: int, cabeceras: List[str]) -> None:
    for col_idx, texto in enumerate(cabeceras, start=1):
        cell = ws.cell(row=fila, column=col_idx, value=texto)
        cell.font = FONT_CAB
        cell.fill = FILL_CAB
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDE_CELDA
    ws.row_dimensions[fila].height = 30


def generar_excel_mediciones(
    salida_excel: Path,
    datos_dxf: Dict[str, Any],
    cat_marcas: Dict[str, Any],
    cat_vertical: Dict[str, Any],
    base_presupuesto: Dict[str, Dict[str, str]],
    proyecto_texto: str,
    municipio: str,
    tipo_via: str,
    velocidad: int,
    base_horizontal: str,
    no_reflectante: bool,
    imagenes_faltantes_word: List[str],
) -> Dict[str, Any]:
    wb = Workbook()
    params_via = cat_vertical["parametros_normativos"]["tipos_via"][tipo_via]
    dims_mm = params_via["dimensiones_mm"]
    retro = params_via["retrorreflexion"]
    senales_db = cat_vertical["senales"]
    marcas_db = cat_marcas["marcas"]
    equiv_rd465 = cat_vertical.get("equivalencias_renombradas_rd465", {})

    # Registro de partidas únicas para la pestaña Resumen Presupuesto
    resumen_partidas_meta: Dict[str, Dict[str, str]] = {}
    resumen_cant_prevista: Dict[str, float] = defaultdict(float)

    def _registrar_partida(partida: Dict[str, str], cant_num: float) -> None:
        cod_p = partida["codigo"]
        if cod_p not in resumen_partidas_meta:
            resumen_partidas_meta[cod_p] = partida
        resumen_cant_prevista[cod_p] += float(cant_num)

    # ------------------------------------------------------------------
    # PESTAÑA 1: Señalización Vertical
    # ------------------------------------------------------------------
    ws_v = wb.active
    ws_v.title = "Señalización Vertical"
    ws_v.views.sheetView[0].showGridLines = True

    ws_v.cell(row=1, column=1, value=f"MEDICIONES DE SEÑALIZACIÓN VERTICAL — {proyecto_texto.upper()}").font = FONT_TITULO
    ws_v.cell(
        row=2, column=1,
        value=f"Municipio: {municipio} | Tipo de vía: {params_via['etiqueta']} | VM < {velocidad} km/h | Normativa: RD 465/2025, 8.1-IC y CIECBC3_2026",
    ).font = FONT_NOTA

    cabs_v = [
        "Código",
        "Código Presupuesto",
        "Base de Datos",
        "Descripción Partida (CIECBC3)",
        "Cantidad",
        "Ud. Base",
        "Grupo",
        "Descripción (RD 465/2025)",
        "Forma",
        "Dimensiones 8.1-IC (mm)",
        "Retrorreflexión",
        "Unidad",
        "Observaciones",
    ]
    _estilizar_cabecera_tabla(ws_v, 4, cabs_v)

    no_encontradas_vert: List[str] = []
    renombradas_detectadas: List[Tuple[str, str]] = []
    img_faltantes_set = set(imagenes_faltantes_word)

    fila_v = 5
    for i, (cod, cant) in enumerate(datos_dxf["verticales"].items()):
        info = senales_db.get(cod)
        if info:
            grupo = ETIQUETAS_GRUPO_VERTICAL.get(info.get("grupo", ""), info.get("grupo", ""))
            desc = f"{info.get('nombre', cod)} — {info.get('descripcion_normativa', '')}".strip(" —")
            forma = info.get("forma", "cuadrada")
            dim = dims_mm.get(forma, dims_mm.get("rectangular", "—"))
            obs = info.get("subgrupo", "")
            if not info.get("imagen"):
                img_faltantes_set.add(cod)
        else:
            no_encontradas_vert.append(cod)
            grupo = ETIQUETAS_GRUPO_VERTICAL.get(_inferir_grupo_vertical(cod), "Sin clasificar")
            desc = "Código no encontrado en el catálogo local RD 465/2025"
            forma = "cuadrada"
            dim = "—"
            obs = "REVISAR: no figura en catálogo local."

        partida, nota_p = asignar_partida_vertical(
            cod, forma, tipo_via, retro["senales_fijas"], base_presupuesto, no_reflectante=no_reflectante
        )
        _registrar_partida(partida, cant)
        if nota_p:
            obs = f"{obs} | {nota_p}".strip(" |")

        if cod in equiv_rd465:
            renombradas_detectadas.append((cod, equiv_rd465[cod]))

        valores = [
            cod,
            partida["codigo"],
            partida["base"],
            partida["descripcion"],
            cant,
            partida["unidad"],
            grupo,
            desc,
            forma.capitalize() if isinstance(forma, str) else forma,
            dim,
            "No refl." if no_reflectante else retro["senales_fijas"],
            "ud",
            obs,
        ]
        fill = FILL_CEBRA if i % 2 == 1 else None
        for col_idx, val in enumerate(valores, start=1):
            c = ws_v.cell(row=fila_v, column=col_idx, value=val)
            c.font = FONT_BOLD if col_idx in (1, 2) else FONT_NORMAL
            c.border = BORDE_CELDA
            if fill:
                c.fill = fill
            if col_idx in (1, 2, 3, 6, 9, 10, 11, 12):
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            elif col_idx == 5:
                c.alignment = Alignment(horizontal="right", vertical="center")
                c.number_format = "#,##0"
            else:
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws_v.row_dimensions[fila_v].height = 30
        fila_v += 1

    ult_fila_v = fila_v - 1
    ws_v.cell(row=fila_v, column=1, value="TOTAL").font = FONT_BOLD
    c_sum = ws_v.cell(row=fila_v, column=5, value=f"=SUM(E5:E{ult_fila_v})" if ult_fila_v >= 5 else 0)
    c_sum.font = FONT_BOLD
    c_sum.number_format = "#,##0"
    c_sum.alignment = Alignment(horizontal="right", vertical="center")
    ws_v.cell(row=fila_v, column=6, value="ud").font = FONT_BOLD
    ws_v.cell(row=fila_v, column=6).alignment = Alignment(horizontal="center", vertical="center")
    for col_idx in range(1, 14):
        cell = ws_v.cell(row=fila_v, column=col_idx)
        cell.fill = FILL_TOTAL
        cell.border = BORDE_TOTAL

    ws_v.auto_filter.ref = f"A4:M{max(4, ult_fila_v)}"
    ws_v.freeze_panes = "A5"
    _ajustar_anchos_columnas(ws_v, {1: 11, 2: 15, 3: 16, 4: 40, 5: 10, 6: 9, 7: 16, 8: 44, 9: 13, 10: 22, 11: 14, 12: 8, 13: 30})

    # ------------------------------------------------------------------
    # PESTAÑA 2: Señalización Horizontal
    # ------------------------------------------------------------------
    ws_h = wb.create_sheet("Señalización Horizontal")
    ws_h.views.sheetView[0].showGridLines = True

    ws_h.cell(row=1, column=1, value=f"MEDICIONES DE SEÑALIZACIÓN HORIZONTAL — {proyecto_texto.upper()}").font = FONT_TITULO
    ws_h.cell(
        row=2, column=1,
        value=(
            f"Municipio: {municipio} | Tipo de vía: {params_via['etiqueta']} | VM < {velocidad} km/h | "
            f"Base líneas: {base_horizontal.upper()} | Reflectante: {'NO' if no_reflectante else 'SÍ'} | CIECBC3_2026"
        ),
    ).font = FONT_NOTA

    cabs_h = [
        "Código",
        "Código Presupuesto",
        "Base de Datos",
        "Descripción Partida (CIECBC3)",
        "Cantidad Presupuesto",
        "Ud. Base",
        "Grupo",
        "Descripción (8.2-IC 2020)",
        "Anchura / Geometría",
        "Unidad",
        "Cantidad / Longitud DXF",
        "Factor Ud. Base",
        "Superficie unitaria 8.2-IC (m²)",
        "Superficie total estimada (m²)",
        "Observaciones",
    ]
    _estilizar_cabecera_tabla(ws_h, 4, cabs_h)

    no_encontradas_marcas: List[str] = []
    pendientes_cad: List[Tuple[str, int, str]] = []
    med_geom = datos_dxf.get("medicion_geom_marca", {})

    fila_h = 5
    for i, (cod, cant_etiq) in enumerate(datos_dxf["marcas"].items()):
        info = marcas_db.get(cod)
        geom = med_geom.get(cod, {})
        es_lineal = es_marca_lineal_o_superficial(cod)

        if info:
            grupo = ETIQUETAS_GRUPO_MARCA.get(info.get("grupo", ""), info.get("grupo", ""))
            desc = f"{info.get('nombre', cod)} — {info.get('descripcion_normativa', '')}".strip(" —")
            partes_g = []
            if info.get("anchura_m"):
                partes_g.append(f"a={_fmt_num_es(info['anchura_m'], 2)} m")
            if info.get("trazo_vano"):
                partes_g.append(info["trazo_vano"])
            if info.get("proporcion_pintada"):
                partes_g.append(f"p={_fmt_num_es(info['proporcion_pintada'], 3)}")
            geom_str = " | ".join(partes_g) or "Según Anexo 1"
            unidad = info.get("unidad_presupuesto", "ud")
            sup_unit = info.get("superficie_unitaria_m2")
            prop = info.get("proporcion_pintada") or 1.0
            anchura = info.get("anchura_m")
            if not info.get("imagen"):
                img_faltantes_set.add(cod)
        else:
            no_encontradas_marcas.append(cod)
            grupo = ETIQUETAS_GRUPO_MARCA.get(_inferir_grupo_marca(cod), "Sin clasificar")
            desc = "Código no encontrado en el catálogo local 8.2-IC"
            geom_str = "—"
            unidad = "m" if es_lineal else "ud"
            sup_unit = None
            prop = 1.0
            anchura = None

        partida, nota_p = asignar_partida_horizontal(
            cod, anchura, base_presupuesto, base_horizontal=base_horizontal, no_reflectante=no_reflectante
        )

        # Coherencia de la columna Unidad con Ud. Base
        if cod == "M-4.3" and partida.get("unidad") in ("m", "m²", "m2"):
            unidad = "m²" if partida["unidad"] == "m2" else partida["unidad"]

        factor_ud = _factor_ud_base(cod) if partida["codigo"] in {"D29IA0220", "D29IA0240", "D29IA0210", "D29IA0230"} else 1

        obs_parts: List[str] = []
        if info and info.get("notas"):
            obs_parts.append(info["notas"])
        if nota_p:
            obs_parts.append(nota_p)

        pendiente_cad = False
        if es_lineal:
            if geom.get("medida_en_cad"):
                capas_txt = ", ".join(geom["capas"])
                if unidad in ("m2", "m²") and geom.get("area_m2", 0) > 0:
                    cant_val: Any = geom["area_m2"]
                    formula_sup = f"=IF(ISNUMBER(K{fila_h}),K{fila_h},0)"
                    obs_parts.append(f"Área medida en capa(s): {capas_txt} ({cant_etiq} etiq.).")
                else:
                    cant_val = geom["longitud_m"]
                    if anchura:
                        factor_sup = round(anchura * prop, 4)
                        formula_sup = f"=IF(ISNUMBER(K{fila_h}),K{fila_h}*{factor_sup},0)"
                    else:
                        formula_sup = f"=IF(AND(ISNUMBER(M{fila_h}),ISNUMBER(K{fila_h})),K{fila_h}*M{fila_h},0)"
                    obs_parts.append(f"Longitud medida en capa(s): {capas_txt} ({cant_etiq} etiq.).")
                cant_pres_num = float(cant_val) * factor_ud
            else:
                pendiente_cad = True
                cant_val = None  # Celda vacía para no sumar etiquetas como m o m²
                formula_sup = f"=IF(AND(ISNUMBER(M{fila_h}),ISNUMBER(K{fila_h})),K{fila_h}*M{fila_h},0)"
                pendientes_cad.append((cod, cant_etiq, f"Sin capa geométrica dedicada para {cod} (unidad: {unidad})."))
                obs_parts.append(f"PENDIENTE medir en CAD ({cant_etiq} etiquetas detectadas en DXF, sin capa dedicada).")
                cant_pres_num = 0.0
        else:
            cant_val = cant_etiq
            formula_sup = f"=IF(AND(ISNUMBER(M{fila_h}),ISNUMBER(K{fila_h})),K{fila_h}*M{fila_h},0)"
            if sup_unit is None:
                obs_parts.append("Superficie variable según inscripción/dígitos (verificar en plano).")
            cant_pres_num = float(cant_val) * factor_ud

        formula_cant_pres = f"=IF(ISNUMBER(K{fila_h}),K{fila_h}*L{fila_h},0)"
        _registrar_partida(partida, cant_pres_num)

        valores = [
            cod,
            partida["codigo"],
            partida["base"],
            partida["descripcion"],
            formula_cant_pres,
            partida["unidad"],
            grupo,
            desc,
            geom_str,
            unidad,
            cant_val,
            factor_ud,
            sup_unit if sup_unit is not None else "Variable",
            formula_sup,
            " ".join(obs_parts).strip(),
        ]
        fill = FILL_AVISO if pendiente_cad else (FILL_CEBRA if i % 2 == 1 else None)
        for col_idx, val in enumerate(valores, start=1):
            c = ws_h.cell(row=fila_h, column=col_idx, value=val)
            c.font = FONT_BOLD if col_idx in (1, 2) else FONT_NORMAL
            c.border = BORDE_CELDA
            if pendiente_cad and col_idx == 11:
                c.fill = FILL_AVISO
            elif fill:
                c.fill = fill
            if col_idx in (1, 2, 3, 6, 10, 12):
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            elif col_idx in (5, 11):
                c.alignment = Alignment(horizontal="right", vertical="center")
                c.number_format = "#,##0.00" if unidad in ("m", "m2", "m²") else "#,##0"
            elif col_idx == 13:
                c.alignment = Alignment(horizontal="right" if isinstance(val, (int, float)) else "center", vertical="center")
                if isinstance(val, (int, float)):
                    c.number_format = "#,##0.000"
            elif col_idx == 14:
                c.alignment = Alignment(horizontal="right", vertical="center")
                c.number_format = "#,##0.00"
            else:
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws_h.row_dimensions[fila_h].height = 32
        fila_h += 1

    ult_fila_h = fila_h - 1
    ws_h.cell(row=fila_h, column=1, value="TOTAL").font = FONT_BOLD
    ws_h.cell(row=fila_h, column=10, value="m²").font = FONT_BOLD
    ws_h.cell(row=fila_h, column=10).alignment = Alignment(horizontal="center", vertical="center")
    c_sum_h = ws_h.cell(row=fila_h, column=14, value=f"=SUM(N5:N{ult_fila_h})" if ult_fila_h >= 5 else 0)
    c_sum_h.font = FONT_BOLD
    c_sum_h.number_format = "#,##0.00"
    c_sum_h.alignment = Alignment(horizontal="right", vertical="center")
    for col_idx in range(1, 16):
        cell = ws_h.cell(row=fila_h, column=col_idx)
        cell.fill = FILL_TOTAL
        cell.border = BORDE_TOTAL

    ws_h.auto_filter.ref = f"A4:O{max(4, ult_fila_h)}"
    ws_h.freeze_panes = "A5"
    _ajustar_anchos_columnas(
        ws_h,
        {1: 11, 2: 15, 3: 16, 4: 42, 5: 15, 6: 9, 7: 17, 8: 42, 9: 25, 10: 8, 11: 15, 12: 12, 13: 15, 14: 16, 15: 38},
    )

    # ------------------------------------------------------------------
    # PESTAÑA OPCIONAL: Balizamiento (solo si se detecta en el DXF)
    # ------------------------------------------------------------------
    bal_items = datos_dxf.get("balizamiento", [])
    ult_fila_b = 0
    if bal_items:
        ws_b = wb.create_sheet("Balizamiento")
        ws_b.views.sheetView[0].showGridLines = True
        ws_b.cell(row=1, column=1, value=f"MEDICIONES DE BALIZAMIENTO — {proyecto_texto.upper()}").font = FONT_TITULO
        ws_b.cell(row=2, column=1, value=f"Municipio: {municipio} | Base: CIECBC3_2026 Viales").font = FONT_NOTA

        cabs_b = [
            "Código",
            "Código Presupuesto",
            "Base de Datos",
            "Descripción Partida (CIECBC3)",
            "Cantidad",
            "Ud. Base",
            "Descripción DXF",
            "Observaciones",
        ]
        _estilizar_cabecera_tabla(ws_b, 4, cabs_b)
        fila_b = 5
        for i, b in enumerate(bal_items):
            partida = _buscar_partida(base_presupuesto, b["codigo_pres"])
            _registrar_partida(partida, b["cantidad"])
            vals = [
                b["codigo_pres"],
                partida["codigo"],
                partida["base"],
                partida["descripcion"],
                b["cantidad"],
                partida["unidad"],
                b["descripcion_dxf"],
                "Detectado en plano DXF.",
            ]
            fill = FILL_CEBRA if i % 2 == 1 else None
            for col_idx, val in enumerate(vals, start=1):
                c = ws_b.cell(row=fila_b, column=col_idx, value=val)
                c.font = FONT_BOLD if col_idx in (1, 2) else FONT_NORMAL
                c.border = BORDE_CELDA
                if fill:
                    c.fill = fill
                c.alignment = Alignment(
                    horizontal="center" if col_idx in (1, 2, 3, 6) else ("right" if col_idx == 5 else "left"),
                    vertical="center",
                    wrap_text=True,
                )
                if col_idx == 5:
                    c.number_format = "#,##0"
            fila_b += 1
        ult_fila_b = fila_b - 1
        ws_b.cell(row=fila_b, column=1, value="TOTAL").font = FONT_BOLD
        c_sb = ws_b.cell(row=fila_b, column=5, value=f"=SUM(E5:E{ult_fila_b})")
        c_sb.font = FONT_BOLD
        c_sb.number_format = "#,##0"
        c_sb.alignment = Alignment(horizontal="right", vertical="center")
        for col_idx in range(1, 9):
            cell = ws_b.cell(row=fila_b, column=col_idx)
            cell.fill = FILL_TOTAL
            cell.border = BORDE_TOTAL
        ws_b.auto_filter.ref = f"A4:H{ult_fila_b}"
        ws_b.freeze_panes = "A5"
        _ajustar_anchos_columnas(ws_b, {1: 14, 2: 16, 3: 16, 4: 44, 5: 11, 6: 9, 7: 30, 8: 28})

    # ------------------------------------------------------------------
    # PESTAÑA RESUMEN: Resumen Presupuesto (lista para Presto, =SUMIF)
    # ------------------------------------------------------------------
    ws_p = wb.create_sheet("Resumen Presupuesto")
    ws_p.views.sheetView[0].showGridLines = True

    ws_p.cell(row=1, column=1, value=f"RESUMEN DE PRESUPUESTO (CIECBC3_2026) — {proyecto_texto.upper()}").font = FONT_TITULO
    ws_p.cell(
        row=2, column=1,
        value=f"Agrupación automática por código CIECBC3_2026 para importación a Presto | Municipio: {municipio} | Tipo de vía: {params_via['etiqueta']}",
    ).font = FONT_NOTA

    cabs_p = ["Código", "Base", "Partida", "Ud", "Cantidad Total"]
    _estilizar_cabecera_tabla(ws_p, 4, cabs_p)

    fila_p = 5
    codigos_ordenados = sorted(resumen_partidas_meta.keys())
    for i, cod_p in enumerate(codigos_ordenados):
        meta = resumen_partidas_meta[cod_p]
        partes_sumif = []
        if ult_fila_v >= 5:
            partes_sumif.append(f"SUMIF('Señalización Vertical'!$B$5:$B${ult_fila_v},A{fila_p},'Señalización Vertical'!$E$5:$E${ult_fila_v})")
        if ult_fila_h >= 5:
            partes_sumif.append(f"SUMIF('Señalización Horizontal'!$B$5:$B${ult_fila_h},A{fila_p},'Señalización Horizontal'!$E$5:$E${ult_fila_h})")
        if ult_fila_b >= 5:
            partes_sumif.append(f"SUMIF('Balizamiento'!$B$5:$B${ult_fila_b},A{fila_p},'Balizamiento'!$E$5:$E${ult_fila_b})")
        formula_sumif = "=" + "+".join(partes_sumif) if partes_sumif else "=0"

        vals = [meta["codigo"], meta["base"], meta["descripcion"], meta["unidad"], formula_sumif]
        fill = FILL_CEBRA if i % 2 == 1 else None
        for col_idx, val in enumerate(vals, start=1):
            c = ws_p.cell(row=fila_p, column=col_idx, value=val)
            c.font = FONT_BOLD if col_idx == 1 else FONT_NORMAL
            c.border = BORDE_CELDA
            if fill:
                c.fill = fill
            if col_idx in (1, 2, 4):
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            elif col_idx == 5:
                c.alignment = Alignment(horizontal="right", vertical="center")
                c.number_format = "#,##0.00" if meta["unidad"] in ("m", "m²") else "#,##0"
            else:
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws_p.row_dimensions[fila_p].height = 24
        fila_p += 1

    ult_fila_p = fila_p - 1
    ws_p.auto_filter.ref = f"A4:E{max(4, ult_fila_p)}"
    ws_p.freeze_panes = "A5"
    _ajustar_anchos_columnas(ws_p, {1: 15, 2: 18, 3: 56, 4: 8, 5: 15})

    # ------------------------------------------------------------------
    # PESTAÑA FINAL: Revisión e Incidencias
    # ------------------------------------------------------------------
    ws_r = wb.create_sheet("Revisión e Incidencias")
    ws_r.views.sheetView[0].showGridLines = True

    ws_r.cell(row=1, column=1, value=f"REVISIÓN E INCIDENCIAS DEL PLANO DXF — {proyecto_texto.upper()}").font = FONT_TITULO
    ws_r.cell(
        row=2, column=1,
        value=f"Archivo DXF: {Path(datos_dxf['dxf_path']).name} | Versión: {datos_dxf['dxf_version']} | Entidades en modelspace: {datos_dxf['total_entidades']}",
    ).font = FONT_NOTA

    cabs_r = ["Tipo de incidencia / registro", "Código / Capa", "Estado", "Detalle / Acción recomendada"]
    _estilizar_cabecera_tabla(ws_r, 4, cabs_r)

    filas_rev: List[Tuple[str, str, str, str]] = []
    for cod in no_encontradas_vert:
        filas_rev.append(("Señal vertical no encontrada", cod, "ERROR", "El código del DXF no existe en el catálogo local RD 465/2025."))
    for cod in no_encontradas_marcas:
        filas_rev.append(("Marca vial no encontrada", cod, "ERROR", "El código del DXF no existe en el catálogo local 8.2-IC (marzo 2020)."))
    for cod, nota in renombradas_detectadas:
        estado_rd = "AVISO" if cod == "S-17a" else "INFO"
        titulo_rd = "Conflicto / cambio RD 465/2025 (PMR)" if cod == "S-17a" else "Verificación RD 465/2025"
        filas_rev.append((titulo_rd, cod, estado_rd, nota))
    for cod in sorted(img_faltantes_set):
        filas_rev.append(("Imagen faltante", cod, "AVISO", "No se encontró archivo PNG para este código en catalogo_senalizacion/imagenes/."))
    for cod, cant_e, msg in pendientes_cad:
        filas_rev.append(("Marca lineal/superficial sin capa geométrica", cod, "AVISO", f"{msg} Etiquetas detectadas: {cant_e}."))

    for info_capa in datos_dxf["capas"]:
        etiqueta = "Capa de señalización" if info_capa["es_senalizacion"] else "Capa DXF general"
        filas_rev.append((
            etiqueta,
            info_capa["capa"],
            "ANALIZADA",
            f"{info_capa['entidades']} entidades ({info_capa['tipos']}).",
        ))

    if not filas_rev:
        filas_rev.append(("Sin incidencias", "—", "OK", "Todos los códigos y capas fueron procesados correctamente."))

    for idx, vals in enumerate(filas_rev, start=5):
        estado = vals[2]
        fill = FILL_AVISO if estado in ("AVISO", "ERROR") else (FILL_SUB if vals[0] == "Capa de señalización" else (FILL_CEBRA if idx % 2 == 1 else None))
        for col_idx, val in enumerate(vals, start=1):
            c = ws_r.cell(row=idx, column=col_idx, value=val)
            c.font = FONT_BOLD if col_idx == 3 else FONT_NORMAL
            c.border = BORDE_CELDA
            if fill:
                c.fill = fill
            c.alignment = Alignment(
                horizontal="center" if col_idx == 3 else "left",
                vertical="center",
                wrap_text=True,
            )

    ws_r.auto_filter.ref = f"A4:D{max(4, 4 + len(filas_rev))}"
    ws_r.freeze_panes = "A5"
    _ajustar_anchos_columnas(ws_r, {1: 38, 2: 32, 3: 13, 4: 58})

    salida_excel.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(salida_excel))

    resumen_consola = [
        (c, resumen_partidas_meta[c]["base"], resumen_partidas_meta[c]["unidad"], resumen_cant_prevista[c], resumen_partidas_meta[c]["descripcion"])
        for c in codigos_ordenados
    ]
    return {
        "no_encontradas_vert": no_encontradas_vert,
        "no_encontradas_marcas": no_encontradas_marcas,
        "pendientes_cad": pendientes_cad,
        "imagenes_faltantes": sorted(img_faltantes_set),
        "avisos_rd465": [(c, n) for c, n in renombradas_detectadas if c == "S-17a"],
        "resumen_presupuesto": resumen_consola,
    }


# ==============================================================================
# PUNTO DE ENTRADA CLI
# ==============================================================================
def main() -> int:
    parser = argparse.ArgumentParser(
        description="Genera el Anejo 8 de Señalización (Word) y sus mediciones CIECBC3_2026 (Excel) desde un plano DXF."
    )
    parser.add_argument("--dxf", type=Path, default=None, help="Ruta al archivo DXF de entrada.")
    parser.add_argument("--plantilla-word", type=Path, default=PLANTILLA_WORD_DEF, help="Plantilla Word base.")
    parser.add_argument("--base-presupuesto", type=Path, default=BASE_PRESUPUESTO_DEF, help="Excel base CIECBC3_2026.")
    parser.add_argument(
        "--proyecto",
        type=str,
        default=None,
        help=f"Nombre del proyecto (si se omite, se inserta '{MARCADOR_PROYECTO_DEF}' en rojo).",
    )
    parser.add_argument("--municipio", type=str, default="Ingenio", help="Municipio para adaptar la Ordenanza municipal.")
    parser.add_argument(
        "--tipo-via",
        type=str,
        choices=["urbano", "travesia", "convencional", "autovia"],
        default="urbano",
        help="Clasificación de la vía según Norma 8.1-IC.",
    )
    parser.add_argument("--velocidad", type=int, default=30, help="Velocidad máxima de referencia en km/h.")
    parser.add_argument(
        "--base-horizontal",
        type=str,
        choices=["general", "viales"],
        default="general",
        help="Base CIECBC3_2026 prioritaria para marcas lineales (por defecto: general; respaldo: viales).",
    )
    parser.add_argument(
        "--no-reflectante",
        action="store_true",
        help="Usar partidas no reflectantes de la Base General cuando proceda.",
    )
    args = parser.parse_args()

    ruta_dxf = args.dxf if args.dxf is not None else autodetectar_dxf()
    if ruta_dxf is None or not ruta_dxf.exists():
        if args.dxf is not None:
            print(f"ERROR: No existe el archivo DXF indicado: {ruta_dxf}", file=sys.stderr)
        return 1

    if not args.plantilla_word.exists():
        print(f"ERROR: No existe la plantilla Word: {args.plantilla_word}", file=sys.stderr)
        return 1
    for p_cat in (JSON_MARCAS, JSON_VERTICAL):
        if not p_cat.exists():
            print(
                f"ERROR: Falta el catálogo local {p_cat}. Ejecuta primero scripts/construir_catalogo_senalizacion.py.",
                file=sys.stderr,
            )
            return 1

    proyecto_texto = args.proyecto.strip() if args.proyecto and args.proyecto.strip() else MARCADOR_PROYECTO_DEF
    sufijo = slug_archivo(args.proyecto) if args.proyecto and args.proyecto.strip() else "Proyecto"

    cat_marcas = json.loads(JSON_MARCAS.read_text(encoding="utf-8"))
    cat_vertical = json.loads(JSON_VERTICAL.read_text(encoding="utf-8"))
    base_presupuesto = cargar_base_presupuesto(args.base_presupuesto)
    print(f"Base de presupuesto cargada: {len(base_presupuesto)} partidas ({args.base_presupuesto.name})")

    print(f"Analizando DXF: {ruta_dxf}")
    datos_dxf = analizar_dxf(ruta_dxf)

    salida_word = DIR_SALIDA / f"Anejo_8_Senalizacion_{sufijo}.docx"
    salida_excel = DIR_SALIDA / f"Mediciones_Senalizacion_{sufijo}.xlsx"

    res_word = generar_word_anejo(
        plantilla_word=args.plantilla_word,
        salida_word=salida_word,
        datos_dxf=datos_dxf,
        cat_marcas=cat_marcas,
        cat_vertical=cat_vertical,
        proyecto_texto=proyecto_texto,
        municipio=args.municipio,
        tipo_via=args.tipo_via,
        velocidad=args.velocidad,
    )
    res_excel = generar_excel_mediciones(
        salida_excel=salida_excel,
        datos_dxf=datos_dxf,
        cat_marcas=cat_marcas,
        cat_vertical=cat_vertical,
        base_presupuesto=base_presupuesto,
        proyecto_texto=proyecto_texto,
        municipio=args.municipio,
        tipo_via=args.tipo_via,
        velocidad=args.velocidad,
        base_horizontal=args.base_horizontal,
        no_reflectante=args.no_reflectante,
        imagenes_faltantes_word=res_word["imagenes_faltantes"],
    )

    print("\n=== RESUMEN DE SEÑALES DETECTADAS ===")
    print(f"Señalización vertical ({sum(datos_dxf['verticales'].values())} ud en {len(datos_dxf['verticales'])} códigos):")
    for cod, cant in datos_dxf["verticales"].items():
        nombre = cat_vertical["senales"].get(cod, {}).get("nombre", "NO ENCONTRADA")
        print(f"  - {cod:10s}: {cant:3d} ud  | {nombre}")

    print(f"\nMarcas viales ({sum(datos_dxf['marcas'].values())} etiquetas en {len(datos_dxf['marcas'])} códigos):")
    for cod, cant in datos_dxf["marcas"].items():
        nombre = cat_marcas["marcas"].get(cod, {}).get("nombre", "NO ENCONTRADA")
        geom = datos_dxf["medicion_geom_marca"].get(cod)
        extra = ""
        if geom:
            extra = f" [CAD: {geom['longitud_m']} m / {geom['area_m2']} m²]" if geom["medida_en_cad"] else " [PENDIENTE medir en CAD]"
        print(f"  - {cod:10s}: {cant:3d} etiq | {nombre}{extra}")

    if datos_dxf["balizamiento"]:
        print(f"\nBalizamiento ({sum(b['cantidad'] for b in datos_dxf['balizamiento'])} ud):")
        for b in datos_dxf["balizamiento"]:
            print(f"  - {b['codigo_pres']}: {b['cantidad']} ud | {b['descripcion_dxf']}")

    print("\n=== RESUMEN DE PARTIDAS CIECBC3_2026 ===")
    for cod_p, base_p, ud_p, cant_p, desc_p in res_excel["resumen_presupuesto"]:
        print(f"  - {cod_p:11s} | {base_p:15s} | {cant_p:7.2f} {ud_p:3s} | {desc_p[:65]}")

    print("\n=== ARCHIVOS GENERADOS ===")
    print(f"  - Word : {salida_word} (nombre de proyecto en rojo: {res_word['menciones_proyecto_rojo']} apariciones)")
    print(f"  - Excel: {salida_excel}")

    print("\n=== INCIDENCIAS Y AVISOS ===")
    print(f"  - Verticales no en catálogo  : {res_excel['no_encontradas_vert'] or 'Ninguna'}")
    print(f"  - Marcas no en catálogo      : {res_excel['no_encontradas_marcas'] or 'Ninguna'}")
    print(f"  - Imágenes faltantes         : {res_excel['imagenes_faltantes'] or 'Ninguna'}")
    print(f"  - Marcas lineales sin capa   : {len(res_excel['pendientes_cad'])}")
    for cod, _, msg in res_excel["pendientes_cad"]:
        print(f"      * {cod}: {msg}")
    if res_excel.get("avisos_rd465"):
        print(f"  - Avisos RD 465/2025 (PMR)   : {len(res_excel['avisos_rd465'])}")
        for cod, msg in res_excel["avisos_rd465"]:
            print(f"      * {cod}: {msg}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
