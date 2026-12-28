#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Comparador de Revisiones (v1 vs. v2) para presupuestos Excel, BC3 y planos DXF.

Soporta:
  - Presupuestos FIEBDC-3 (.bc3)
  - Presupuestos / mediciones Excel (.xlsx)
  - Planos CAD DXF (.dxf) con ezdxf

Genera en salidas/Comparativas/ (por defecto):
  - Comparativa_<v1>_vs_<v2>.xlsx
  - Informe_Comparativa_<v1>_vs_<v2>.txt
"""

from __future__ import annotations

import argparse
import math
import re
import sys
import unicodedata
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

try:
    import ezdxf
    from ezdxf.tools.text import plain_mtext as _ezdxf_plain_mtext
except ImportError:  # pragma: no cover
    ezdxf = None
    _ezdxf_plain_mtext = None

# ---------------------------------------------------------------------------
# Constantes de estado y estilos corporativos
# ---------------------------------------------------------------------------
ESTADO_ANADIDO = "AÑADIDO"
ESTADO_ELIMINADO = "ELIMINADO"
ESTADO_MODIFICADO = "MODIFICADO"
ESTADO_SIN_CAMBIOS = "SIN CAMBIOS"

DEFAULT_SALIDA = "salidas/Comparativas"
DEFAULT_TOL_PRESUPUESTO = 0.001
DEFAULT_TOL_DXF = 0.01

COLOR_HEADER = "1B365D"
COLOR_SUBHEADER = "E2E8F0"
COLOR_BORDER = "CBD5E1"
COLOR_ANADIDO_BG = "D1E7DD"
COLOR_ANADIDO_FG = "0F5132"
COLOR_ELIMINADO_BG = "F8D7DA"
COLOR_ELIMINADO_FG = "842029"
COLOR_MODIFICADO_BG = "FFF3CD"
COLOR_MODIFICADO_FG = "664D03"
COLOR_SIN_CAMBIOS_FG = "475569"

ESTADO_FILL = {
    ESTADO_ANADIDO: PatternFill("solid", fgColor=COLOR_ANADIDO_BG),
    ESTADO_ELIMINADO: PatternFill("solid", fgColor=COLOR_ELIMINADO_BG),
    ESTADO_MODIFICADO: PatternFill("solid", fgColor=COLOR_MODIFICADO_BG),
}
ESTADO_FONT_COLOR = {
    ESTADO_ANADIDO: COLOR_ANADIDO_FG,
    ESTADO_ELIMINADO: COLOR_ELIMINADO_FG,
    ESTADO_MODIFICADO: COLOR_MODIFICADO_FG,
    ESTADO_SIN_CAMBIOS: COLOR_SIN_CAMBIOS_FG,
}
HEADER_FILL = PatternFill("solid", fgColor=COLOR_HEADER)
HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
SUBHEADER_FILL = PatternFill("solid", fgColor=COLOR_SUBHEADER)
BOLD_FONT = Font(name="Calibri", size=10, bold=True, color="0F172A")
NORMAL_FONT = Font(name="Calibri", size=10, color="1E293B")
TITLE_FONT = Font(name="Calibri", size=14, bold=True, color=COLOR_HEADER)
THIN_SIDE = Side(style="thin", color=COLOR_BORDER)
CELL_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

ORDEN_ESTADOS = {
    ESTADO_ANADIDO: 0,
    ESTADO_MODIFICADO: 1,
    ESTADO_ELIMINADO: 2,
    ESTADO_SIN_CAMBIOS: 3,
}


# ---------------------------------------------------------------------------
# Utilidades generales
# ---------------------------------------------------------------------------
def normalizar_texto(val: Any) -> str:
    """Normaliza a minúsculas sin tildes ni espacios sobrantes."""
    if val is None:
        return ""
    s = str(val).strip().lower()
    s = "".join(
        ch for ch in unicodedata.normalize("NFKD", s) if not unicodedata.combining(ch)
    )
    s = re.sub(r"\s+", " ", s)
    return s


def limpiar_espacios(val: Any) -> str:
    if val is None:
        return ""
    return re.sub(r"\s+", " ", str(val)).strip()


def sanitizar_nombre_archivo(nombre: str, max_len: int = 45) -> str:
    s = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', "_", nombre.strip())
    s = re.sub(r"\s+", "_", s)
    s = re.sub(r"_+", "_", s).strip("._")
    if len(s) > max_len:
        s = s[:max_len].rstrip("._")
    return s or "archivo"


def parse_numero(val: Any) -> Optional[float]:
    """Convierte números en formato europeo (1.234,56) o anglosajón (1,234.56)."""
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        if math.isnan(val) or math.isinf(val):
            return None
        return float(val)
    s = str(val).strip()
    if not s:
        return None
    s = s.replace("€", "").replace("$", "").replace("%", "").replace("\xa0", " ").strip()
    s = s.replace(" ", "")
    if not s or s in ("-", "--", "N/A", "n/a"):
        return None
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        parts = s.split(",")
        if len(parts) == 2 and len(parts[1]) <= 6:
            s = s.replace(",", ".")
        else:
            s = s.replace(",", "")
    try:
        num = float(s)
        if math.isnan(num) or math.isinf(num):
            return None
        return num
    except ValueError:
        return None


def calc_pct(v1: float, v2: float) -> Optional[float]:
    if abs(v1) < 1e-12:
        return None if abs(v2) < 1e-12 else None
    return (v2 - v1) / abs(v1)


def fmt_moneda(val: Optional[float]) -> str:
    if val is None:
        return "-"
    s = f"{val:,.2f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".") + " €"


def fmt_num(val: Optional[float], dec: int = 3) -> str:
    if val is None:
        return "-"
    s = f"{val:,.{dec}f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def fmt_pct(val: Optional[float]) -> str:
    if val is None:
        return "N/A"
    return f"{val * 100:+.2f} %".replace(".", ",")


def detectar_tipo(v1: Path, v2: Path, tipo_param: str = "auto") -> str:
    t = (tipo_param or "auto").strip().lower()
    if t in ("bc3", "xlsx", "dxf"):
        return t
    ext1 = v1.suffix.lower()
    ext2 = v2.suffix.lower()
    ext = ext1 or ext2
    if ext1 and ext2 and ext1 != ext2:
        raise ValueError(
            f"Los archivos tienen extensiones distintas ({ext1} vs {ext2}). "
            "Usa dos archivos del mismo tipo."
        )
    if ext == ".bc3":
        return "bc3"
    if ext in (".xlsx", ".xlsm"):
        return "xlsx"
    if ext == ".dxf":
        return "dxf"
    raise ValueError(
        f"Formato no soportado: '{ext}'. Formatos admitidos: .bc3, .xlsx, .dxf."
    )


# ---------------------------------------------------------------------------
# A) COMPARADOR BC3 (FIEBDC-3 / Presto / CIEC)
# ---------------------------------------------------------------------------
def _leer_texto_bc3(path: Path) -> Tuple[str, str]:
    """Lee un archivo BC3 detectando codificación sin dañar tildes ni ñ."""
    raw = path.read_bytes()
    header_ascii = raw[:400].decode("ascii", errors="ignore").upper()

    orden: List[str] = []
    if raw.startswith(b"\xef\xbb\xbf") or "UTF-8" in header_ascii or "UTF8" in header_ascii:
        orden.extend(["utf-8-sig", "cp1252", "latin-1"])
    elif "850" in header_ascii or "IBM850" in header_ascii:
        orden.extend(["cp850", "cp1252", "latin-1", "utf-8-sig"])
    elif "ANSI" in header_ascii or "1252" in header_ascii or "WINDOWS" in header_ascii:
        orden.extend(["cp1252", "utf-8-sig", "latin-1"])
    else:
        orden.extend(["utf-8-sig", "cp1252", "latin-1"])

    for enc in orden:
        try:
            return raw.decode(enc), enc
        except UnicodeDecodeError:
            continue
    return raw.decode("latin-1", errors="replace"), "latin-1"


def _parsear_bc3(path: Path) -> Dict[str, Any]:
    """Parsea registros ~C, ~D y ~M de un archivo FIEBDC-3."""
    texto, encoding = _leer_texto_bc3(path)
    # Unir líneas de continuación: cada registro comienza con '~'
    registros: List[str] = []
    actual: List[str] = []
    for linea in texto.splitlines():
        if linea.startswith("~"):
            if actual:
                registros.append("\n".join(actual))
            actual = [linea]
        elif actual:
            actual.append(linea)
    if actual:
        registros.append("\n".join(actual))

    conceptos: Dict[str, Dict[str, Any]] = {}
    descomp: Dict[str, List[Tuple[str, float, float]]] = defaultdict(list)
    mediciones: Dict[Tuple[str, str], float] = defaultdict(float)
    tiene_medicion: set[Tuple[str, str]] = set()

    for reg in registros:
        partes = reg.split("|")
        tag = partes[0].strip().upper()

        if tag == "~C" and len(partes) >= 2:
            raw_code = partes[1].strip()
            if not raw_code:
                continue
            codigo = raw_code.split("\\")[0].strip()
            unidad = limpiar_espacios(partes[2]) if len(partes) > 2 else ""
            resumen = limpiar_espacios(partes[3]) if len(partes) > 3 else ""
            precio_raw = partes[4].strip() if len(partes) > 4 else ""
            precio = 0.0
            if precio_raw:
                for tok in precio_raw.split("\\"):
                    p = parse_numero(tok)
                    if p is not None:
                        precio = p
                        break
            fecha = limpiar_espacios(partes[5]) if len(partes) > 5 else ""
            tipo = limpiar_espacios(partes[6]) if len(partes) > 6 else ""
            conceptos[codigo] = {
                "codigo": codigo,
                "unidad": unidad,
                "descripcion": resumen,
                "precio": precio,
                "fecha": fecha,
                "tipo": tipo,
            }

        elif tag == "~D" and len(partes) >= 3:
            padre = partes[1].strip().split("\\")[0].strip()
            if not padre:
                continue
            # En FIEBDC-3 los hijos van en campo 2: hijo\factor\rendimiento\hijo2\factor2\rendimiento2\...
            tokens = partes[2].split("\\")
            # Eliminar el último token vacío típico tras el '\' final
            while tokens and tokens[-1].strip() == "":
                tokens.pop()
            i = 0
            while i < len(tokens):
                hijo = tokens[i].strip()
                if not hijo:
                    i += 3
                    continue
                factor = parse_numero(tokens[i + 1]) if i + 1 < len(tokens) else None
                rend = parse_numero(tokens[i + 2]) if i + 2 < len(tokens) else None
                factor_val = 1.0 if factor is None else factor
                rend_val = 1.0 if rend is None else rend
                descomp[padre].append((hijo, factor_val, rend_val))
                i += 3

        elif tag == "~M" and len(partes) >= 4:
            rel_tokens = [t.strip() for t in partes[1].split("\\")]
            if len(rel_tokens) >= 2:
                padre, hijo = rel_tokens[0], rel_tokens[1]
            elif len(rel_tokens) == 1:
                padre, hijo = "", rel_tokens[0]
            else:
                continue

            total_med = parse_numero(partes[3]) if len(partes) > 3 else None
            if total_med is None and len(partes) > 4:
                # Calcular desde líneas de detalle (tuplas de 6: tipo\coment\uds\largo\ancho\alto)
                det_tokens = partes[4].split("\\")
                suma = 0.0
                encontro_linea = False
                i = 0
                while i + 5 < len(det_tokens):
                    tipo_linea = det_tokens[i].strip()
                    if tipo_linea not in ("1", "2"):  # omitir subtotales
                        dims = [parse_numero(det_tokens[i + j]) for j in (2, 3, 4, 5)]
                        activos = [d for d in dims if d is not None]
                        if activos:
                            prod = 1.0
                            for d in activos:
                                prod *= d
                            suma += prod
                            encontro_linea = True
                    i += 6
                if encontro_linea:
                    total_med = suma

            if total_med is not None:
                mediciones[(padre, hijo)] += total_med
                tiene_medicion.add((padre, hijo))

    # Detectar código raíz
    todos_hijos = {h for hijos in descomp.values() for (h, _, _) in hijos}
    raiz: Optional[str] = None
    if "##" in descomp or "##" in conceptos:
        raiz = "##"
    else:
        candidatos_double = [c for c in descomp if c.endswith("##")]
        if candidatos_double:
            raiz = candidatos_double[0]
        else:
            candidatos_hash = [c for c in descomp if c.endswith("#") and c not in todos_hijos]
            if candidatos_hash:
                raiz = candidatos_hash[0]
            else:
                huerfanos = [c for c in descomp if c not in todos_hijos]
                if huerfanos:
                    raiz = huerfanos[0]

    def _es_capitulo(cod: str) -> bool:
        return cod.endswith("#") and not cod.endswith("##")

    def _obtener_rend_arista(padre: str, hijo: str, rend_d: float) -> float:
        if (padre, hijo) in tiene_medicion:
            return mediciones[(padre, hijo)]
        return rend_d

    # Calcular precio unitario efectivo de cada concepto
    memo_precio: Dict[str, float] = {}

    def _precio_efectivo(cod: str, visitados: set[str]) -> float:
        if cod in memo_precio:
            return memo_precio[cod]
        if cod in visitados:
            return 0.0
        c_info = conceptos.get(cod, {})
        c_precio = float(c_info.get("precio") or 0.0)
        hijos = descomp.get(cod, [])
        es_cap_o_raiz = cod.endswith("#")

        if es_cap_o_raiz and hijos:
            total = 0.0
            nv = visitados | {cod}
            for h, factor, rend_d in hijos:
                rend = _obtener_rend_arista(cod, h, rend_d)
                total += factor * rend * _precio_efectivo(h, nv)
            memo_precio[cod] = total
            return total

        if c_precio != 0.0:
            memo_precio[cod] = c_precio
            return c_precio

        if hijos:
            total = 0.0
            nv = visitados | {cod}
            for h, factor, rend_d in hijos:
                rend = _obtener_rend_arista(cod, h, rend_d)
                total += factor * rend * _precio_efectivo(h, nv)
            memo_precio[cod] = total
            return total

        memo_precio[cod] = 0.0
        return 0.0

    partidas: Dict[str, Dict[str, Any]] = {}
    capitulos: Dict[str, Dict[str, Any]] = {}

    def _recorrer(cod: str, mult_padre: float, cap_actual: str, visitados: set[str]) -> None:
        if cod in visitados:
            return
        nv = visitados | {cod}
        hijos = descomp.get(cod, [])
        for h, factor, rend_d in hijos:
            rend = _obtener_rend_arista(cod, h, rend_d)
            qty = mult_padre * factor * rend
            if _es_capitulo(h):
                c_info = conceptos.get(h, {})
                cap_desc = c_info.get("descripcion", h)
                cap_importe = qty * _precio_efectivo(h, nv)
                if h not in capitulos:
                    capitulos[h] = {
                        "codigo": h,
                        "descripcion": cap_desc,
                        "unidad": c_info.get("unidad", ""),
                        "importe": 0.0,
                        "n_partidas": 0,
                    }
                capitulos[h]["importe"] += cap_importe
                _recorrer(h, qty, h, nv)
            else:
                c_info = conceptos.get(h, {})
                pu = _precio_efectivo(h, nv)
                imp = qty * pu
                if h not in partidas:
                    partidas[h] = {
                        "codigo": h,
                        "descripcion": c_info.get("descripcion", ""),
                        "unidad": c_info.get("unidad", ""),
                        "medicion": 0.0,
                        "precio": pu,
                        "importe": 0.0,
                        "capitulo": cap_actual or "SIN CAPÍTULO",
                        "tipo": c_info.get("tipo", ""),
                    }
                partidas[h]["medicion"] += qty
                partidas[h]["importe"] += imp
                if cap_actual and cap_actual in capitulos:
                    capitulos[cap_actual]["n_partidas"] += 1

    if raiz and raiz in descomp:
        _recorrer(raiz, 1.0, "", set())
        pem_total = sum(p["importe"] for p in partidas.values())
    else:
        # Fallback para archivos planos con solo ~C
        for cod, c_info in conceptos.items():
            if cod.endswith("#"):
                continue
            partidas[cod] = {
                "codigo": cod,
                "descripcion": c_info.get("descripcion", ""),
                "unidad": c_info.get("unidad", ""),
                "medicion": 1.0,
                "precio": float(c_info.get("precio") or 0.0),
                "importe": float(c_info.get("precio") or 0.0),
                "capitulo": "GENERAL",
                "tipo": c_info.get("tipo", ""),
            }
        pem_total = sum(p["importe"] for p in partidas.values())

    return {
        "encoding": encoding,
        "raiz": raiz or "",
        "conceptos": conceptos,
        "partidas": partidas,
        "capitulos": capitulos,
        "pem_total": pem_total,
    }


def comparar_bc3(v1_path: Path, v2_path: Path, tol: float) -> Dict[str, Any]:
    d1 = _parsear_bc3(v1_path)
    d2 = _parsear_bc3(v2_path)

    p1 = d1["partidas"]
    p2 = d2["partidas"]
    codigos = sorted(set(p1.keys()) | set(p2.keys()))

    filas: List[Dict[str, Any]] = []
    for cod in codigos:
        a = p1.get(cod)
        b = p2.get(cod)
        if a is None and b is not None:
            filas.append({
                "estado": ESTADO_ANADIDO,
                "codigo": cod,
                "capitulo": b["capitulo"],
                "descripcion_v1": "",
                "descripcion_v2": b["descripcion"],
                "unidad_v1": "",
                "unidad_v2": b["unidad"],
                "cantidad_v1": None,
                "cantidad_v2": round(b["medicion"], 6),
                "dif_cantidad": round(b["medicion"], 6),
                "pct_cantidad": None,
                "precio_v1": None,
                "precio_v2": round(b["precio"], 6),
                "dif_precio": round(b["precio"], 6),
                "pct_precio": None,
                "importe_v1": 0.0,
                "importe_v2": round(b["importe"], 4),
                "dif_importe": round(b["importe"], 4),
                "pct_importe": None,
                "campos_modificados": "Partida nueva",
                "observaciones": "",
            })
        elif b is None and a is not None:
            filas.append({
                "estado": ESTADO_ELIMINADO,
                "codigo": cod,
                "capitulo": a["capitulo"],
                "descripcion_v1": a["descripcion"],
                "descripcion_v2": "",
                "unidad_v1": a["unidad"],
                "unidad_v2": "",
                "cantidad_v1": round(a["medicion"], 6),
                "cantidad_v2": None,
                "dif_cantidad": round(-a["medicion"], 6),
                "pct_cantidad": -1.0 if abs(a["medicion"]) > 1e-12 else None,
                "precio_v1": round(a["precio"], 6),
                "precio_v2": None,
                "dif_precio": round(-a["precio"], 6),
                "pct_precio": -1.0 if abs(a["precio"]) > 1e-12 else None,
                "importe_v1": round(a["importe"], 4),
                "importe_v2": 0.0,
                "dif_importe": round(-a["importe"], 4),
                "pct_importe": -1.0 if abs(a["importe"]) > 1e-12 else None,
                "campos_modificados": "Partida eliminada",
                "observaciones": "",
            })
        elif a is not None and b is not None:
            cambios: List[str] = []
            if abs(b["medicion"] - a["medicion"]) > tol:
                cambios.append("Medición")
            if abs(b["precio"] - a["precio"]) > tol:
                cambios.append("Precio")
            if abs(b["importe"] - a["importe"]) > tol:
                cambios.append("Importe")
            if limpiar_espacios(b["unidad"]) != limpiar_espacios(a["unidad"]):
                cambios.append("Unidad")
            if limpiar_espacios(b["descripcion"]) != limpiar_espacios(a["descripcion"]):
                cambios.append("Descripción")

            estado = ESTADO_MODIFICADO if cambios else ESTADO_SIN_CAMBIOS
            filas.append({
                "estado": estado,
                "codigo": cod,
                "capitulo": b["capitulo"] or a["capitulo"],
                "descripcion_v1": a["descripcion"],
                "descripcion_v2": b["descripcion"],
                "unidad_v1": a["unidad"],
                "unidad_v2": b["unidad"],
                "cantidad_v1": round(a["medicion"], 6),
                "cantidad_v2": round(b["medicion"], 6),
                "dif_cantidad": round(b["medicion"] - a["medicion"], 6),
                "pct_cantidad": calc_pct(a["medicion"], b["medicion"]),
                "precio_v1": round(a["precio"], 6),
                "precio_v2": round(b["precio"], 6),
                "dif_precio": round(b["precio"] - a["precio"], 6),
                "pct_precio": calc_pct(a["precio"], b["precio"]),
                "importe_v1": round(a["importe"], 4),
                "importe_v2": round(b["importe"], 4),
                "dif_importe": round(b["importe"] - a["importe"], 4),
                "pct_importe": calc_pct(a["importe"], b["importe"]),
                "campos_modificados": ", ".join(cambios),
                "observaciones": "",
            })

    # Resumen por capítulos
    caps_keys = sorted(set(d1["capitulos"].keys()) | set(d2["capitulos"].keys()))
    capitulos_comp: List[Dict[str, Any]] = []
    for ck in caps_keys:
        c1 = d1["capitulos"].get(ck)
        c2 = d2["capitulos"].get(ck)
        i1 = c1["importe"] if c1 else 0.0
        i2 = c2["importe"] if c2 else 0.0
        desc1 = c1["descripcion"] if c1 else ""
        desc2 = c2["descripcion"] if c2 else ""
        if c1 is None:
            est = ESTADO_ANADIDO
        elif c2 is None:
            est = ESTADO_ELIMINADO
        elif abs(i2 - i1) > tol or limpiar_espacios(desc1) != limpiar_espacios(desc2):
            est = ESTADO_MODIFICADO
        else:
            est = ESTADO_SIN_CAMBIOS
        capitulos_comp.append({
            "estado": est,
            "codigo": ck,
            "descripcion": desc2 or desc1,
            "importe_v1": round(i1, 2),
            "importe_v2": round(i2, 2),
            "dif_importe": round(i2 - i1, 2),
            "pct_importe": calc_pct(i1, i2),
        })

    filas.sort(key=lambda r: (ORDEN_ESTADOS[r["estado"]], r["codigo"]))
    solo_cambios = [r for r in filas if r["estado"] != ESTADO_SIN_CAMBIOS]
    conteo = Counter(r["estado"] for r in filas)
    pem1 = round(d1["pem_total"], 2)
    pem2 = round(d2["pem_total"], 2)

    return {
        "tipo": "bc3",
        "v1": str(v1_path),
        "v2": str(v2_path),
        "v1_nombre": v1_path.name,
        "v2_nombre": v2_path.name,
        "tolerancia": tol,
        "hoja": "",
        "encoding_v1": d1["encoding"],
        "encoding_v2": d2["encoding"],
        "filas": filas,
        "solo_cambios": solo_cambios,
        "capitulos": capitulos_comp,
        "resumen": {
            "total_registros": len(filas),
            "anadidos": conteo[ESTADO_ANADIDO],
            "eliminados": conteo[ESTADO_ELIMINADO],
            "modificados": conteo[ESTADO_MODIFICADO],
            "sin_cambios": conteo[ESTADO_SIN_CAMBIOS],
            "tiene_importes": True,
            "pem_v1": pem1,
            "pem_v2": pem2,
            "dif_pem": round(pem2 - pem1, 2),
            "pct_pem": calc_pct(pem1, pem2),
        },
    }


# ---------------------------------------------------------------------------
# B) COMPARADOR EXCEL (.xlsx)
# ---------------------------------------------------------------------------
_ALIAS_COLS: Dict[str, List[str]] = {
    "codigo": ["codigo", "cod", "clave", "ref", "referencia", "codigo partida", "id", "partida"],
    "descripcion": [
        "descripcion", "descripcion partida", "resumen", "concepto",
        "denominacion", "titulo", "unidad de obra", "partida",
    ],
    "unidad": ["ud", "unidad", "ud base", "u", "unid", "unidades", "ud.", "u."],
    "cantidad": [
        "cantidad", "cantidad total", "cantidad presupuesto",
        "medicion", "mediciones", "cant", "med", "uds",
    ],
    "precio": [
        "precio", "precio unitario", "p.u", "pu", "precio unidad",
        "unitario", "importe unitario",
    ],
    "importe": [
        "importe", "total", "subtotal", "importe total", "total importe",
        "valor", "presupuesto",
    ],
}


def _limpiar_alias(txt: str) -> str:
    n = normalizar_texto(txt)
    n = n.replace(".", " ").replace(":", " ").replace("_", " ").replace("-", " ")
    return re.sub(r"\s+", " ", n).strip()


def _mapear_cabecera(row_vals: Sequence[Any]) -> Dict[str, int]:
    """Devuelve {campo_canonico: indice_columna} para una fila candidata."""
    asignados: Dict[str, int] = {}
    cols_usadas: set[int] = set()

    norm_cells = [_limpiar_alias(v) for v in row_vals]

    # Primera pasada: coincidencias exactas (priorizando campos específicos antes que 'partida')
    orden_campos = ["codigo", "unidad", "cantidad", "precio", "importe", "descripcion"]
    for campo in orden_campos:
        for alias in _ALIAS_COLS[campo]:
            if alias == "partida":
                continue
            for idx, cell in enumerate(norm_cells):
                if idx in cols_usadas or not cell:
                    continue
                if cell == alias:
                    asignados[campo] = idx
                    cols_usadas.add(idx)
                    break
            if campo in asignados:
                break

    # Segunda pasada: coincidencia por subcadena / 'partida'
    for campo in orden_campos:
        if campo in asignados:
            continue
        for alias in _ALIAS_COLS[campo]:
            if len(alias) < 3 and alias != "ud":
                continue
            for idx, cell in enumerate(norm_cells):
                if idx in cols_usadas or not cell:
                    continue
                if alias == cell or (len(alias) >= 4 and alias in cell):
                    if campo == "codigo" and "descripcion" not in asignados and alias == "partida":
                        continue
                    asignados[campo] = idx
                    cols_usadas.add(idx)
                    break
            if campo in asignados:
                break

    return asignados


def _detectar_cabecera_excel(ws_val) -> Tuple[Optional[int], Dict[str, int]]:
    mejor_fila: Optional[int] = None
    mejor_mapa: Dict[str, int] = {}
    mejor_score = 0

    max_scan = min(ws_val.max_row or 0, 35)
    for r_idx in range(1, max_scan + 1):
        vals = [ws_val.cell(row=r_idx, column=c).value for c in range(1, (ws_val.max_column or 0) + 1)]
        if not any(v is not None and str(v).strip() for v in vals):
            continue
        mapa = _mapear_cabecera(vals)
        tiene_id = ("codigo" in mapa) or ("descripcion" in mapa)
        if not tiene_id:
            continue
        score = len(mapa) * 10
        if "codigo" in mapa:
            score += 5
        if "descripcion" in mapa:
            score += 3
        if "importe" in mapa:
            score += 3
        if "cantidad" in mapa:
            score += 2
        if "precio" in mapa:
            score += 2
        if len(mapa) >= 2 and score > mejor_score:
            mejor_score = score
            mejor_fila = r_idx
            mejor_mapa = mapa
    return mejor_fila, mejor_mapa


def _es_fila_total(codigo: str, desc: str) -> bool:
    if codigo:
        return False
    d = normalizar_texto(desc)
    return bool(re.match(r"^(total|suma|pem|presupuesto|subtotal)\b", d))


def _leer_hoja_excel(ws_val, ws_fml, nombre_hoja: str) -> Tuple[List[Dict[str, Any]], Dict[str, int], int]:
    hdr_row, mapa = _detectar_cabecera_excel(ws_val)
    if hdr_row is None or not mapa:
        return [], {}, 0

    filas: List[Dict[str, Any]] = []
    max_row = ws_val.max_row or 0

    def _get(ws, r: int, campo: str) -> Any:
        c = mapa.get(campo)
        if c is None:
            return None
        return ws.cell(row=r, column=c + 1).value

    for r in range(hdr_row + 1, max_row + 1):
        raw_cod = _get(ws_val, r, "codigo")
        raw_desc = _get(ws_val, r, "descripcion")
        raw_ud = _get(ws_val, r, "unidad")
        raw_cant = _get(ws_val, r, "cantidad")
        raw_prec = _get(ws_val, r, "precio")
        raw_imp = _get(ws_val, r, "importe")

        if all(v is None or str(v).strip() == "" for v in (raw_cod, raw_desc, raw_ud, raw_cant, raw_prec, raw_imp)):
            continue

        codigo = limpiar_espacios(raw_cod)
        desc = limpiar_espacios(raw_desc)
        unidad = limpiar_espacios(raw_ud)

        # Saltar posibles cabeceras repetidas
        if normalizar_texto(codigo) in ("codigo", "cod", "cod.") and normalizar_texto(desc) in ("descripcion", "concepto", "resumen", ""):
            continue
        if _es_fila_total(codigo, desc):
            continue

        cant = parse_numero(raw_cant)
        prec = parse_numero(raw_prec)
        imp = parse_numero(raw_imp)

        obs: List[str] = []
        fml_cant = _get(ws_fml, r, "cantidad")
        fml_prec = _get(ws_fml, r, "precio")
        fml_imp = _get(ws_fml, r, "importe")

        if cant is None and isinstance(fml_cant, str) and fml_cant.startswith("="):
            obs.append("Cantidad: fórmula sin caché")
        if prec is None and isinstance(fml_prec, str) and fml_prec.startswith("="):
            obs.append("Precio: fórmula sin caché")
        if imp is None:
            if isinstance(fml_imp, str) and fml_imp.startswith("="):
                if cant is not None and prec is not None:
                    imp = cant * prec
                    obs.append("Importe calculado (fórmula sin caché)")
                else:
                    obs.append("Importe: fórmula sin caché")
            elif cant is not None and prec is not None:
                imp = cant * prec

        # Ignorar filas de ruido sin código ni importe ni cantidad/precio
        if not codigo and cant is None and prec is None and imp is None:
            continue

        filas.append({
            "hoja": nombre_hoja,
            "fila_excel": r,
            "codigo": codigo,
            "descripcion": desc,
            "unidad": unidad,
            "cantidad": cant,
            "precio": prec,
            "importe": imp,
            "observaciones": "; ".join(obs),
        })

    return filas, mapa, hdr_row


def _seleccionar_hojas_excel(wb1, wb2, hoja_param: Optional[str]) -> List[Tuple[str, str]]:
    """Devuelve lista de pares (nombre_hoja_v1, nombre_hoja_v2) a comparar."""
    if hoja_param:
        target = normalizar_texto(hoja_param)
        s1 = next((s for s in wb1.sheetnames if normalizar_texto(s) == target), None)
        s2 = next((s for s in wb2.sheetnames if normalizar_texto(s) == target), None)
        if not s1 or not s2:
            raise ValueError(
                f"La hoja '{hoja_param}' no existe en ambos libros. "
                f"v1: {wb1.sheetnames} | v2: {wb2.sheetnames}"
            )
        return [(s1, s2)]

    # Coincidentes (insensible a mayúsculas/tildes)
    map1 = {normalizar_texto(s): s for s in wb1.sheetnames}
    map2 = {normalizar_texto(s): s for s in wb2.sheetnames}
    comunes = [k for k in map1 if k in map2]

    prioridades = ("presupuesto", "medicion", "mediciones", "partidas", "cuadro", "resumen")
    if comunes:
        # Verificar qué hojas coincidentes tienen cabeceras de presupuesto
        validas: List[Tuple[str, str, str]] = []
        for k in comunes:
            _, m1 = _detectar_cabecera_excel(wb1[map1[k]])
            _, m2 = _detectar_cabecera_excel(wb2[map2[k]])
            if m1 and m2:
                validas.append((k, map1[k], map2[k]))
        if validas:
            # Si hay una hoja principal explícita llamada presupuesto/mediciones, usar esa
            principales = [v for v in validas if any(p in v[0] for p in ("presupuesto", "medicion"))]
            if principales and len(validas) > 1:
                return [(v[1], v[2]) for v in principales[:1]]
            return [(v[1], v[2]) for v in validas]
        # Si no se detectó cabecera clara, priorizar por nombre o primera común
        for p in prioridades:
            for k in comunes:
                if p in k:
                    return [(map1[k], map2[k])]
        return [(map1[comunes[0]], map2[comunes[0]])]

    # Sin nombres coincidentes: tomar la mejor hoja de cada libro
    def _mejor_hoja(wb) -> str:
        best_s = wb.sheetnames[0]
        best_score = -1
        for s in wb.sheetnames:
            _, m = _detectar_cabecera_excel(wb[s])
            score = len(m) * 10
            ns = normalizar_texto(s)
            if any(p in ns for p in ("presupuesto", "medicion")):
                score += 15
            if score > best_score:
                best_score = score
                best_s = s
        return best_s

    return [(_mejor_hoja(wb1), _mejor_hoja(wb2))]


def _indexar_filas_excel(filas: List[Dict[str, Any]], multi_hoja: bool) -> Dict[str, Dict[str, Any]]:
    """Indexa filas por Código, o por Código + Descripción si hay repetidos."""
    conteo_cod = Counter(
        (r["hoja"] if multi_hoja else "", normalizar_texto(r["codigo"]))
        for r in filas
    )
    usadas: Dict[str, int] = defaultdict(int)
    idx: Dict[str, Dict[str, Any]] = {}
    for r in filas:
        prefijo = f"{r['hoja']}::" if multi_hoja else ""
        cod_n = normalizar_texto(r["codigo"])
        if cod_n and conteo_cod[(r["hoja"] if multi_hoja else "", cod_n)] == 1:
            base_key = f"{prefijo}{cod_n}"
        else:
            base_key = f"{prefijo}{cod_n}||{normalizar_texto(r['descripcion'])}"
        usadas[base_key] += 1
        key = base_key if usadas[base_key] == 1 else f"{base_key}#{usadas[base_key]}"
        idx[key] = r
    return idx


def listar_hojas_excel(path: Path) -> List[str]:
    wb = openpyxl.load_workbook(str(path), read_only=True, data_only=True)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def comparar_excel(
    v1_path: Path,
    v2_path: Path,
    tol: float,
    hoja: Optional[str] = None,
) -> Dict[str, Any]:
    wb1_val = openpyxl.load_workbook(str(v1_path), data_only=True)
    wb1_fml = openpyxl.load_workbook(str(v1_path), data_only=False)
    wb2_val = openpyxl.load_workbook(str(v2_path), data_only=True)
    wb2_fml = openpyxl.load_workbook(str(v2_path), data_only=False)
    try:
        pares = _seleccionar_hojas_excel(wb1_val, wb2_val, hoja)
        multi = len(pares) > 1

        filas_v1: List[Dict[str, Any]] = []
        filas_v2: List[Dict[str, Any]] = []
        hojas_comparadas: List[str] = []

        for s1, s2 in pares:
            f1, _, _ = _leer_hoja_excel(wb1_val[s1], wb1_fml[s1], s1)
            f2, _, _ = _leer_hoja_excel(wb2_val[s2], wb2_fml[s2], s2)
            # Normalizar etiqueta de hoja para el emparejamiento si tienen distinto nombre
            if s1 != s2:
                etiqueta = f"{s1} vs {s2}"
                for r in f1:
                    r["hoja"] = etiqueta
                for r in f2:
                    r["hoja"] = etiqueta
                hojas_comparadas.append(etiqueta)
            else:
                hojas_comparadas.append(s1)
            filas_v1.extend(f1)
            filas_v2.extend(f2)
    finally:
        wb1_val.close()
        wb1_fml.close()
        wb2_val.close()
        wb2_fml.close()

    # Si un código se repite en v1 o en v2, usar (codigo, descripcion) en ambos lados
    cods_rep_v1 = {
        k
        for k, c in Counter((x["hoja"] if multi else "", normalizar_texto(x["codigo"])) for x in filas_v1).items()
        if c > 1 or not k[1]
    }
    cods_rep_v2 = {
        k
        for k, c in Counter((x["hoja"] if multi else "", normalizar_texto(x["codigo"])) for x in filas_v2).items()
        if c > 1 or not k[1]
    }
    cods_rep = cods_rep_v1 | cods_rep_v2

    def _indexar_consistente(rows: List[Dict[str, Any]]) -> Dict[str, Dict[str, Any]]:
        cnt: Dict[str, int] = defaultdict(int)
        out: Dict[str, Dict[str, Any]] = {}
        for r in rows:
            h_key = r["hoja"] if multi else ""
            c_norm = normalizar_texto(r["codigo"])
            pref = f"{h_key}::" if multi else ""
            if (h_key, c_norm) in cods_rep:
                base = f"{pref}{c_norm}||{normalizar_texto(r['descripcion'])}"
            else:
                base = f"{pref}{c_norm}"
            cnt[base] += 1
            k = base if cnt[base] == 1 else f"{base}#{cnt[base]}"
            out[k] = r
        return out

    idx1 = _indexar_consistente(filas_v1)
    idx2 = _indexar_consistente(filas_v2)
    todas_keys = sorted(set(idx1.keys()) | set(idx2.keys()))

    def _diff_num(a: Optional[float], b: Optional[float]) -> Tuple[Optional[float], Optional[float]]:
        if a is None and b is None:
            return None, None
        av = 0.0 if a is None else a
        bv = 0.0 if b is None else b
        return round(bv - av, 6), calc_pct(av, bv)

    filas_res: List[Dict[str, Any]] = []
    pem1 = 0.0
    pem2 = 0.0
    tiene_importes = False

    for k in todas_keys:
        a = idx1.get(k)
        b = idx2.get(k)
        if a is None and b is not None:
            if b["importe"] is not None:
                pem2 += b["importe"]
                tiene_importes = True
            filas_res.append({
                "estado": ESTADO_ANADIDO,
                "hoja": b["hoja"],
                "codigo": b["codigo"],
                "descripcion_v1": "",
                "descripcion_v2": b["descripcion"],
                "unidad_v1": "",
                "unidad_v2": b["unidad"],
                "cantidad_v1": None,
                "cantidad_v2": b["cantidad"],
                "dif_cantidad": b["cantidad"],
                "pct_cantidad": None,
                "precio_v1": None,
                "precio_v2": b["precio"],
                "dif_precio": b["precio"],
                "pct_precio": None,
                "importe_v1": None,
                "importe_v2": b["importe"],
                "dif_importe": b["importe"],
                "pct_importe": None,
                "campos_modificados": "Fila nueva",
                "observaciones": b["observaciones"],
            })
        elif b is None and a is not None:
            if a["importe"] is not None:
                pem1 += a["importe"]
                tiene_importes = True
            filas_res.append({
                "estado": ESTADO_ELIMINADO,
                "hoja": a["hoja"],
                "codigo": a["codigo"],
                "descripcion_v1": a["descripcion"],
                "descripcion_v2": "",
                "unidad_v1": a["unidad"],
                "unidad_v2": "",
                "cantidad_v1": a["cantidad"],
                "cantidad_v2": None,
                "dif_cantidad": -a["cantidad"] if a["cantidad"] is not None else None,
                "pct_cantidad": -1.0 if a["cantidad"] is not None and abs(a["cantidad"]) > 1e-12 else None,
                "precio_v1": a["precio"],
                "precio_v2": None,
                "dif_precio": -a["precio"] if a["precio"] is not None else None,
                "pct_precio": -1.0 if a["precio"] is not None and abs(a["precio"]) > 1e-12 else None,
                "importe_v1": a["importe"],
                "importe_v2": None,
                "dif_importe": -a["importe"] if a["importe"] is not None else None,
                "pct_importe": -1.0 if a["importe"] is not None and abs(a["importe"]) > 1e-12 else None,
                "campos_modificados": "Fila eliminada",
                "observaciones": a["observaciones"],
            })
        elif a is not None and b is not None:
            if a["importe"] is not None:
                pem1 += a["importe"]
                tiene_importes = True
            if b["importe"] is not None:
                pem2 += b["importe"]
                tiene_importes = True

            cambios: List[str] = []
            for campo, label in (("cantidad", "Cantidad"), ("precio", "Precio"), ("importe", "Importe")):
                av, bv = a[campo], b[campo]
                if av is None and bv is None:
                    continue
                if av is None or bv is None or abs(bv - av) > tol:
                    cambios.append(label)
            if limpiar_espacios(a["unidad"]) != limpiar_espacios(b["unidad"]):
                cambios.append("Unidad")
            if limpiar_espacios(a["descripcion"]) != limpiar_espacios(b["descripcion"]):
                cambios.append("Descripción")

            dc, pc = _diff_num(a["cantidad"], b["cantidad"])
            dp, pp = _diff_num(a["precio"], b["precio"])
            di, pi = _diff_num(a["importe"], b["importe"])

            obs_list = [x for x in (a["observaciones"], b["observaciones"]) if x]
            estado = ESTADO_MODIFICADO if cambios else ESTADO_SIN_CAMBIOS
            filas_res.append({
                "estado": estado,
                "hoja": b["hoja"] or a["hoja"],
                "codigo": b["codigo"] or a["codigo"],
                "descripcion_v1": a["descripcion"],
                "descripcion_v2": b["descripcion"],
                "unidad_v1": a["unidad"],
                "unidad_v2": b["unidad"],
                "cantidad_v1": a["cantidad"],
                "cantidad_v2": b["cantidad"],
                "dif_cantidad": dc,
                "pct_cantidad": pc,
                "precio_v1": a["precio"],
                "precio_v2": b["precio"],
                "dif_precio": dp,
                "pct_precio": pp,
                "importe_v1": a["importe"],
                "importe_v2": b["importe"],
                "dif_importe": di,
                "pct_importe": pi,
                "campos_modificados": ", ".join(cambios),
                "observaciones": " | ".join(dict.fromkeys(obs_list)),
            })

    filas_res.sort(key=lambda r: (ORDEN_ESTADOS[r["estado"]], r["hoja"], r["codigo"]))
    solo_cambios = [r for r in filas_res if r["estado"] != ESTADO_SIN_CAMBIOS]
    conteo = Counter(r["estado"] for r in filas_res)

    resumen: Dict[str, Any] = {
        "total_registros": len(filas_res),
        "anadidos": conteo[ESTADO_ANADIDO],
        "eliminados": conteo[ESTADO_ELIMINADO],
        "modificados": conteo[ESTADO_MODIFICADO],
        "sin_cambios": conteo[ESTADO_SIN_CAMBIOS],
        "tiene_importes": tiene_importes,
    }
    if tiene_importes:
        resumen.update({
            "pem_v1": round(pem1, 2),
            "pem_v2": round(pem2, 2),
            "dif_pem": round(pem2 - pem1, 2),
            "pct_pem": calc_pct(pem1, pem2),
        })

    return {
        "tipo": "xlsx",
        "v1": str(v1_path),
        "v2": str(v2_path),
        "v1_nombre": v1_path.name,
        "v2_nombre": v2_path.name,
        "tolerancia": tol,
        "hoja": ", ".join(hojas_comparadas),
        "filas": filas_res,
        "solo_cambios": solo_cambios,
        "resumen": resumen,
    }


# ---------------------------------------------------------------------------
# C) COMPARADOR DXF (.dxf con ezdxf)
# ---------------------------------------------------------------------------
def _lwpoly_longitud_area(entity) -> Tuple[float, float]:
    """Calcula longitud y área exacta (incluyendo bulges) de una LWPOLYLINE."""
    pts = list(entity.get_points("xyb"))
    n = len(pts)
    if n < 2:
        return 0.0, 0.0
    is_closed = bool(entity.closed)
    segs = n if is_closed else n - 1
    longitud = 0.0
    area_shoelace = 0.0
    area_bulge = 0.0

    for i in range(segs):
        x1, y1, bulge = pts[i]
        x2, y2, _ = pts[(i + 1) % n]
        dx = x2 - x1
        dy = y2 - y1
        chord = math.hypot(dx, dy)
        if abs(bulge) > 1e-10 and chord > 1e-12:
            theta = 4.0 * math.atan(abs(bulge))
            sin_half = math.sin(theta / 2.0)
            if abs(sin_half) > 1e-12:
                r = chord / (2.0 * sin_half)
                longitud += r * theta
                seg_area = 0.5 * r * r * (theta - math.sin(theta))
                area_bulge += seg_area if bulge > 0 else -seg_area
            else:
                longitud += chord
        else:
            longitud += chord
        if is_closed:
            area_shoelace += (x1 * y2 - x2 * y1)

    area = abs(0.5 * area_shoelace + area_bulge) if is_closed else 0.0
    return longitud, area


def _polyline_longitud_area(entity) -> Tuple[float, float]:
    verts = list(entity.vertices)
    n = len(verts)
    if n < 2:
        return 0.0, 0.0
    is_closed = bool(entity.is_closed)
    segs = n if is_closed else n - 1
    longitud = 0.0
    area_shoelace = 0.0
    for i in range(segs):
        p1 = verts[i].dxf.location
        p2 = verts[(i + 1) % n].dxf.location
        longitud += math.sqrt((p2.x - p1.x) ** 2 + (p2.y - p1.y) ** 2 + (p2.z - p1.z) ** 2)
        if is_closed:
            area_shoelace += (p1.x * p2.y - p2.x * p1.y)
    area = abs(0.5 * area_shoelace) if is_closed else 0.0
    return longitud, area


def _area_poligono(pts: Sequence[Tuple[float, float]]) -> float:
    n = len(pts)
    if n < 3:
        return 0.0
    s = 0.0
    for i in range(n):
        x1, y1 = pts[i]
        x2, y2 = pts[(i + 1) % n]
        s += x1 * y2 - x2 * y1
    return abs(0.5 * s)


def _hatch_area(entity) -> float:
    """Calcula área aproximada/exacta de los contornos de un HATCH."""
    total = 0.0
    try:
        from ezdxf import path as ez_path  # type: ignore

        for bp in entity.paths:
            try:
                p = ez_path.from_hatch_boundary_path(bp)
                verts = [(v.x, v.y) for v in p.flattening(distance=0.05)]
                total += _area_poligono(verts)
            except Exception:
                # Fallback polyline
                if hasattr(bp, "vertices") and bp.vertices:
                    pts = [(v[0], v[1]) for v in bp.vertices]
                    total += _area_poligono(pts)
    except Exception:
        for bp in entity.paths:
            if hasattr(bp, "vertices") and bp.vertices:
                pts = [(v[0], v[1]) for v in bp.vertices]
                total += _area_poligono(pts)
    return total


def _limpiar_mtext(raw: str) -> str:
    """Elimina códigos de formato CAD de textos MTEXT."""
    if not raw:
        return ""
    txt = raw
    if _ezdxf_plain_mtext is not None:
        try:
            txt = _ezdxf_plain_mtext(txt)
        except Exception:
            pass
    txt = txt.replace("\\P", " ").replace("\\p", " ").replace("\\~", " ")
    # Eliminar secuencias residuales \f...; \H...; \C...; \W...; \A...; etc.
    txt = re.sub(r"\\[a-zA-Z][^;\\]*;", "", txt)
    txt = re.sub(r"\\[LlOoKk]", "", txt)
    txt = txt.replace("{", "").replace("}", "")
    return limpiar_espacios(txt)


def _analizar_dxf(path: Path) -> Dict[str, Any]:
    if ezdxf is None:
        raise RuntimeError("Falta la dependencia 'ezdxf'. Instálala con pip install ezdxf.")
    doc = ezdxf.readfile(str(path))
    msp = doc.modelspace()

    capas: Dict[str, Dict[str, Any]] = defaultdict(
        lambda: {
            "total_entidades": 0,
            "por_tipo": Counter(),
            "longitud": 0.0,
            "area": 0.0,
        }
    )
    bloques: Counter[Tuple[str, str]] = Counter()
    textos: Counter[Tuple[str, str]] = Counter()

    for e in msp:
        dxftype = e.dxftype()
        capa = str(getattr(e.dxf, "layer", "0") or "0")
        c_data = capas[capa]
        c_data["total_entidades"] += 1
        c_data["por_tipo"][dxftype] += 1

        try:
            if dxftype == "LINE":
                s = e.dxf.start
                end = e.dxf.end
                c_data["longitud"] += math.sqrt(
                    (end.x - s.x) ** 2 + (end.y - s.y) ** 2 + (end.z - s.z) ** 2
                )
            elif dxftype == "LWPOLYLINE":
                lon, ar = _lwpoly_longitud_area(e)
                c_data["longitud"] += lon
                c_data["area"] += ar
            elif dxftype == "POLYLINE":
                lon, ar = _polyline_longitud_area(e)
                c_data["longitud"] += lon
                c_data["area"] += ar
            elif dxftype == "ARC":
                ang = (float(e.dxf.end_angle) - float(e.dxf.start_angle)) % 360.0
                c_data["longitud"] += float(e.dxf.radius) * math.radians(ang)
            elif dxftype == "CIRCLE":
                r = float(e.dxf.radius)
                c_data["longitud"] += 2.0 * math.pi * r
            elif dxftype == "HATCH":
                c_data["area"] += _hatch_area(e)
            elif dxftype == "INSERT":
                nombre_bloque = str(getattr(e.dxf, "name", "") or "").strip()
                bloques[(nombre_bloque, capa)] += 1
            elif dxftype == "TEXT":
                txt = limpiar_espacios(getattr(e.dxf, "text", "") or "")
                if txt:
                    textos[(txt, capa)] += 1
            elif dxftype == "MTEXT":
                raw = getattr(e, "text", "") or ""
                txt = _limpiar_mtext(raw)
                if txt:
                    textos[(txt, capa)] += 1
        except Exception:
            # No abortar el análisis por una entidad puntual malformada
            continue

    return {"capas": capas, "bloques": bloques, "textos": textos}


def _fmt_tipos(counter: Counter[str]) -> str:
    if not counter:
        return "-"
    return ", ".join(f"{k}:{v}" for k, v in sorted(counter.items()))


def comparar_dxf(v1_path: Path, v2_path: Path, tol: float) -> Dict[str, Any]:
    d1 = _analizar_dxf(v1_path)
    d2 = _analizar_dxf(v2_path)

    # 1. Comparativa por Capas
    todas_capas = sorted(set(d1["capas"].keys()) | set(d2["capas"].keys()))
    comp_capas: List[Dict[str, Any]] = []
    for capa in todas_capas:
        a = d1["capas"].get(capa)
        b = d2["capas"].get(capa)
        if a is None and b is not None:
            comp_capas.append({
                "estado": ESTADO_ANADIDO,
                "categoria": "Capa",
                "clave": capa,
                "capa": capa,
                "entidades_v1": 0,
                "entidades_v2": b["total_entidades"],
                "dif_entidades": b["total_entidades"],
                "tipos_v1": "-",
                "tipos_v2": _fmt_tipos(b["por_tipo"]),
                "longitud_v1": 0.0,
                "longitud_v2": round(b["longitud"], 4),
                "dif_longitud": round(b["longitud"], 4),
                "area_v1": 0.0,
                "area_v2": round(b["area"], 4),
                "dif_area": round(b["area"], 4),
                "campos_modificados": "Capa nueva",
            })
        elif b is None and a is not None:
            comp_capas.append({
                "estado": ESTADO_ELIMINADO,
                "categoria": "Capa",
                "clave": capa,
                "capa": capa,
                "entidades_v1": a["total_entidades"],
                "entidades_v2": 0,
                "dif_entidades": -a["total_entidades"],
                "tipos_v1": _fmt_tipos(a["por_tipo"]),
                "tipos_v2": "-",
                "longitud_v1": round(a["longitud"], 4),
                "longitud_v2": 0.0,
                "dif_longitud": round(-a["longitud"], 4),
                "area_v1": round(a["area"], 4),
                "area_v2": 0.0,
                "dif_area": round(-a["area"], 4),
                "campos_modificados": "Capa eliminada",
            })
        elif a is not None and b is not None:
            cambios: List[str] = []
            if a["total_entidades"] != b["total_entidades"] or dict(a["por_tipo"]) != dict(b["por_tipo"]):
                cambios.append("Entidades")
            if abs(b["longitud"] - a["longitud"]) > tol:
                cambios.append("Longitud")
            if abs(b["area"] - a["area"]) > tol:
                cambios.append("Área")
            est = ESTADO_MODIFICADO if cambios else ESTADO_SIN_CAMBIOS
            comp_capas.append({
                "estado": est,
                "categoria": "Capa",
                "clave": capa,
                "capa": capa,
                "entidades_v1": a["total_entidades"],
                "entidades_v2": b["total_entidades"],
                "dif_entidades": b["total_entidades"] - a["total_entidades"],
                "tipos_v1": _fmt_tipos(a["por_tipo"]),
                "tipos_v2": _fmt_tipos(b["por_tipo"]),
                "longitud_v1": round(a["longitud"], 4),
                "longitud_v2": round(b["longitud"], 4),
                "dif_longitud": round(b["longitud"] - a["longitud"], 4),
                "area_v1": round(a["area"], 4),
                "area_v2": round(b["area"], 4),
                "dif_area": round(b["area"] - a["area"], 4),
                "campos_modificados": ", ".join(cambios),
            })

    # 2. Comparativa por Bloques (INSERT)
    todos_bloques = sorted(set(d1["bloques"].keys()) | set(d2["bloques"].keys()))
    comp_bloques: List[Dict[str, Any]] = []
    for nombre_b, capa in todos_bloques:
        q1 = d1["bloques"].get((nombre_b, capa), 0)
        q2 = d2["bloques"].get((nombre_b, capa), 0)
        if q1 == 0 and q2 > 0:
            est, detalle = ESTADO_ANADIDO, "Bloque añadido"
        elif q2 == 0 and q1 > 0:
            est, detalle = ESTADO_ELIMINADO, "Bloque eliminado"
        elif q1 != q2:
            est, detalle = ESTADO_MODIFICADO, "Cantidad"
        else:
            est, detalle = ESTADO_SIN_CAMBIOS, ""
        comp_bloques.append({
            "estado": est,
            "categoria": "Bloque",
            "nombre": nombre_b,
            "capa": capa,
            "cantidad_v1": q1,
            "cantidad_v2": q2,
            "dif_cantidad": q2 - q1,
            "campos_modificados": detalle,
        })

    # 3. Comparativa por Textos y Etiquetas
    todos_textos = sorted(set(d1["textos"].keys()) | set(d2["textos"].keys()))
    comp_textos: List[Dict[str, Any]] = []
    for txt, capa in todos_textos:
        q1 = d1["textos"].get((txt, capa), 0)
        q2 = d2["textos"].get((txt, capa), 0)
        if q1 == 0 and q2 > 0:
            est, detalle = ESTADO_ANADIDO, "Etiqueta añadida"
        elif q2 == 0 and q1 > 0:
            est, detalle = ESTADO_ELIMINADO, "Etiqueta eliminada"
        elif q1 != q2:
            est, detalle = ESTADO_MODIFICADO, "Repeticiones"
        else:
            est, detalle = ESTADO_SIN_CAMBIOS, ""
        comp_textos.append({
            "estado": est,
            "categoria": "Texto",
            "texto": txt,
            "capa": capa,
            "cantidad_v1": q1,
            "cantidad_v2": q2,
            "dif_cantidad": q2 - q1,
            "campos_modificados": detalle,
        })

    comp_capas.sort(key=lambda r: (ORDEN_ESTADOS[r["estado"]], r["capa"]))
    comp_bloques.sort(key=lambda r: (ORDEN_ESTADOS[r["estado"]], r["capa"], r["nombre"]))
    comp_textos.sort(key=lambda r: (ORDEN_ESTADOS[r["estado"]], r["capa"], r["texto"]))

    # Vista unificada para tabla web y hoja "Solo Cambios"
    unificadas: List[Dict[str, Any]] = []
    for r in comp_capas:
        det_v1 = f"{r['entidades_v1']} ent. | {r['longitud_v1']:.2f} m | {r['area_v1']:.2f} m²"
        det_v2 = f"{r['entidades_v2']} ent. | {r['longitud_v2']:.2f} m | {r['area_v2']:.2f} m²"
        unificadas.append({
            "estado": r["estado"],
            "categoria": "Capa",
            "codigo": r["capa"],
            "capa": r["capa"],
            "descripcion": f"Entidades: {r['tipos_v2'] if r['tipos_v2'] != '-' else r['tipos_v1']}",
            "valor_v1": det_v1,
            "valor_v2": det_v2,
            "diferencia": f"Δent={r['dif_entidades']:+d} | ΔL={r['dif_longitud']:+.2f} m | ΔA={r['dif_area']:+.2f} m²",
            "campos_modificados": r["campos_modificados"],
        })
    for r in comp_bloques:
        unificadas.append({
            "estado": r["estado"],
            "categoria": "Bloque",
            "codigo": r["nombre"],
            "capa": r["capa"],
            "descripcion": f"Bloque '{r['nombre']}' en capa '{r['capa']}'",
            "valor_v1": f"{r['cantidad_v1']} ud.",
            "valor_v2": f"{r['cantidad_v2']} ud.",
            "diferencia": f"{r['dif_cantidad']:+d} ud.",
            "campos_modificados": r["campos_modificados"],
        })
    for r in comp_textos:
        unificadas.append({
            "estado": r["estado"],
            "categoria": "Texto",
            "codigo": r["texto"],
            "capa": r["capa"],
            "descripcion": f"Etiqueta en capa '{r['capa']}'",
            "valor_v1": f"{r['cantidad_v1']} ud.",
            "valor_v2": f"{r['cantidad_v2']} ud.",
            "diferencia": f"{r['dif_cantidad']:+d} ud.",
            "campos_modificados": r["campos_modificados"],
        })

    solo_cambios = [r for r in unificadas if r["estado"] != ESTADO_SIN_CAMBIOS]
    conteo = Counter(r["estado"] for r in unificadas)

    long_v1 = round(sum(r["longitud_v1"] for r in comp_capas), 3)
    long_v2 = round(sum(r["longitud_v2"] for r in comp_capas), 3)
    area_v1 = round(sum(r["area_v1"] for r in comp_capas), 3)
    area_v2 = round(sum(r["area_v2"] for r in comp_capas), 3)

    return {
        "tipo": "dxf",
        "v1": str(v1_path),
        "v2": str(v2_path),
        "v1_nombre": v1_path.name,
        "v2_nombre": v2_path.name,
        "tolerancia": tol,
        "hoja": "",
        "capas": comp_capas,
        "bloques": comp_bloques,
        "textos": comp_textos,
        "filas": unificadas,
        "solo_cambios": solo_cambios,
        "resumen": {
            "total_registros": len(unificadas),
            "anadidos": conteo[ESTADO_ANADIDO],
            "eliminados": conteo[ESTADO_ELIMINADO],
            "modificados": conteo[ESTADO_MODIFICADO],
            "sin_cambios": conteo[ESTADO_SIN_CAMBIOS],
            "tiene_importes": False,
            "capas_cambios": sum(1 for r in comp_capas if r["estado"] != ESTADO_SIN_CAMBIOS),
            "bloques_cambios": sum(1 for r in comp_bloques if r["estado"] != ESTADO_SIN_CAMBIOS),
            "textos_cambios": sum(1 for r in comp_textos if r["estado"] != ESTADO_SIN_CAMBIOS),
            "longitud_total_v1": long_v1,
            "longitud_total_v2": long_v2,
            "dif_longitud_total": round(long_v2 - long_v1, 3),
            "area_total_v1": area_v1,
            "area_total_v2": area_v2,
            "dif_area_total": round(area_v2 - area_v1, 3),
        },
    }


# ---------------------------------------------------------------------------
# GENERACIÓN DE SALIDAS (Excel formateado + Informe TXT)
# ---------------------------------------------------------------------------
def _estilizar_hoja_tabla(
    ws,
    headers: List[str],
    rows: List[List[Any]],
    estado_col_idx: int = 0,
    num_formats: Optional[Dict[int, str]] = None,
) -> None:
    num_formats = num_formats or {}
    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = CELL_BORDER
    ws.row_dimensions[1].height = 28

    for r_offset, row_vals in enumerate(rows, start=2):
        estado = str(row_vals[estado_col_idx]) if estado_col_idx < len(row_vals) else ""
        fill = ESTADO_FILL.get(estado)
        fg_color = ESTADO_FONT_COLOR.get(estado, "1E293B")
        for c_idx, val in enumerate(row_vals, start=1):
            cell = ws.cell(row=r_offset, column=c_idx, value=val)
            cell.border = CELL_BORDER
            if fill is not None:
                cell.fill = fill
            if c_idx - 1 == estado_col_idx:
                cell.font = Font(name="Calibri", size=10, bold=True, color=fg_color)
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.font = NORMAL_FONT
                if c_idx - 1 in num_formats:
                    cell.number_format = num_formats[c_idx - 1]
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)

    # Auto-filtros y paneles inmovilizados
    if rows:
        last_col = get_column_letter(len(headers))
        ws.auto_filter.ref = f"A1:{last_col}{len(rows) + 1}"
    ws.freeze_panes = "A2"

    # Autoajuste de anchos
    for c_idx, h in enumerate(headers, start=1):
        max_len = len(str(h))
        for r_vals in rows[:500]:
            val = r_vals[c_idx - 1] if c_idx - 1 < len(r_vals) else ""
            if val is None:
                continue
            max_len = max(max_len, len(str(val)))
        ws.column_dimensions[get_column_letter(c_idx)].width = min(max(max_len + 3, 12), 54)


def _construir_filas_excel_presupuesto(filas: List[Dict[str, Any]], incluir_capitulo: bool) -> Tuple[List[str], List[List[Any]], Dict[int, str]]:
    if incluir_capitulo:
        headers = [
            "Estado", "Código", "Capítulo", "Descripción v1", "Descripción v2",
            "Ud v1", "Ud v2", "Cant. v1", "Cant. v2", "Δ Cant.", "% Cant.",
            "Precio v1", "Precio v2", "Δ Precio", "% Precio",
            "Importe v1", "Importe v2", "Δ Importe", "% Importe",
            "Campos modificados", "Observaciones",
        ]
        num_fmts = {
            7: "#,##0.000", 8: "#,##0.000", 9: "+#,##0.000;-#,##0.000;0.000", 10: "+0.00%;-0.00%;0.00%",
            11: '#,##0.00 "€"', 12: '#,##0.00 "€"', 13: '+#,##0.00 "€";-#,##0.00 "€";0.00 "€"', 14: "+0.00%;-0.00%;0.00%",
            15: '#,##0.00 "€"', 16: '#,##0.00 "€"', 17: '+#,##0.00 "€";-#,##0.00 "€";0.00 "€"', 18: "+0.00%;-0.00%;0.00%",
        }
        rows = [
            [
                r["estado"], r["codigo"], r.get("capitulo", ""),
                r["descripcion_v1"], r["descripcion_v2"],
                r["unidad_v1"], r["unidad_v2"],
                r["cantidad_v1"], r["cantidad_v2"], r["dif_cantidad"], r["pct_cantidad"],
                r["precio_v1"], r["precio_v2"], r["dif_precio"], r["pct_precio"],
                r["importe_v1"], r["importe_v2"], r["dif_importe"], r["pct_importe"],
                r["campos_modificados"], r.get("observaciones", ""),
            ]
            for r in filas
        ]
        return headers, rows, num_fmts

    headers = [
        "Estado", "Hoja", "Código", "Descripción v1", "Descripción v2",
        "Ud v1", "Ud v2", "Cant. v1", "Cant. v2", "Δ Cant.", "% Cant.",
        "Precio v1", "Precio v2", "Δ Precio", "% Precio",
        "Importe v1", "Importe v2", "Δ Importe", "% Importe",
        "Campos modificados", "Observaciones",
    ]
    num_fmts = {
        7: "#,##0.000", 8: "#,##0.000", 9: "+#,##0.000;-#,##0.000;0.000", 10: "+0.00%;-0.00%;0.00%",
        11: '#,##0.00 "€"', 12: '#,##0.00 "€"', 13: '+#,##0.00 "€";-#,##0.00 "€";0.00 "€"', 14: "+0.00%;-0.00%;0.00%",
        15: '#,##0.00 "€"', 16: '#,##0.00 "€"', 17: '+#,##0.00 "€";-#,##0.00 "€";0.00 "€"', 18: "+0.00%;-0.00%;0.00%",
    }
    rows = [
        [
            r["estado"], r.get("hoja", ""), r["codigo"],
            r["descripcion_v1"], r["descripcion_v2"],
            r["unidad_v1"], r["unidad_v2"],
            r["cantidad_v1"], r["cantidad_v2"], r["dif_cantidad"], r["pct_cantidad"],
            r["precio_v1"], r["precio_v2"], r["dif_precio"], r["pct_precio"],
            r["importe_v1"], r["importe_v2"], r["dif_importe"], r["pct_importe"],
            r["campos_modificados"], r.get("observaciones", ""),
        ]
        for r in filas
    ]
    return headers, rows, num_fmts


def _escribir_resumen_ejecutivo(ws, resultado: Dict[str, Any], fecha_str: str) -> None:
    ws.views.sheetView[0].showGridLines = False
    ws.merge_cells("A1:C1")
    title = ws["A1"]
    title.value = "INFORME COMPARATIVO DE REVISIONES (v1 vs. v2)"
    title.font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    title.fill = HEADER_FILL
    title.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 34

    res = resultado["resumen"]
    datos_meta = [
        ("Tipo de archivo", resultado["tipo"].upper()),
        ("Archivo v1 (Base)", resultado["v1_nombre"]),
        ("Ruta v1", resultado["v1"]),
        ("Archivo v2 (Revisión)", resultado["v2_nombre"]),
        ("Ruta v2", resultado["v2"]),
        ("Fecha de comparativa", fecha_str),
        ("Tolerancia numérica", resultado["tolerancia"]),
    ]
    if resultado.get("hoja"):
        datos_meta.append(("Hoja(s) comparada(s)", resultado["hoja"]))
    if resultado["tipo"] == "bc3":
        datos_meta.append(("Codificación detectada", f"v1: {resultado.get('encoding_v1')} | v2: {resultado.get('encoding_v2')}"))

    row = 3
    ws.cell(row=row, column=1, value="METADATOS").font = BOLD_FONT
    ws.cell(row=row, column=1).fill = SUBHEADER_FILL
    ws.cell(row=row, column=2, value="VALOR").font = BOLD_FONT
    ws.cell(row=row, column=2).fill = SUBHEADER_FILL
    ws.cell(row=row, column=1).border = CELL_BORDER
    ws.cell(row=row, column=2).border = CELL_BORDER
    row += 1
    for k, v in datos_meta:
        c1 = ws.cell(row=row, column=1, value=k)
        c2 = ws.cell(row=row, column=2, value=v)
        c1.font = BOLD_FONT
        c2.font = NORMAL_FONT
        c1.border = CELL_BORDER
        c2.border = CELL_BORDER
        row += 1

    row += 1
    ws.cell(row=row, column=1, value="RESUMEN DE CAMBIOS").font = HEADER_FONT
    ws.cell(row=row, column=1).fill = HEADER_FILL
    ws.cell(row=row, column=2, value="CONTEO").font = HEADER_FONT
    ws.cell(row=row, column=2).fill = HEADER_FILL
    ws.cell(row=row, column=1).border = CELL_BORDER
    ws.cell(row=row, column=2).border = CELL_BORDER
    row += 1

    kpis = [
        ("Total registros comparados", res["total_registros"], None, None),
        (ESTADO_ANADIDO, res["anadidos"], ESTADO_FILL[ESTADO_ANADIDO], COLOR_ANADIDO_FG),
        (ESTADO_ELIMINADO, res["eliminados"], ESTADO_FILL[ESTADO_ELIMINADO], COLOR_ELIMINADO_FG),
        (ESTADO_MODIFICADO, res["modificados"], ESTADO_FILL[ESTADO_MODIFICADO], COLOR_MODIFICADO_FG),
        (ESTADO_SIN_CAMBIOS, res["sin_cambios"], None, COLOR_SIN_CAMBIOS_FG),
    ]
    for label, val, fill, fg in kpis:
        c1 = ws.cell(row=row, column=1, value=label)
        c2 = ws.cell(row=row, column=2, value=val)
        c1.border = CELL_BORDER
        c2.border = CELL_BORDER
        c1.font = Font(name="Calibri", size=10, bold=True, color=fg or "0F172A")
        c2.font = Font(name="Calibri", size=10, bold=True, color=fg or "0F172A")
        c2.alignment = Alignment(horizontal="right")
        if fill:
            c1.fill = fill
            c2.fill = fill
        row += 1

    if res.get("tiene_importes"):
        row += 1
        ws.cell(row=row, column=1, value="RESUMEN ECONÓMICO (PEM)").font = HEADER_FONT
        ws.cell(row=row, column=1).fill = HEADER_FILL
        ws.cell(row=row, column=2, value="VALOR").font = HEADER_FONT
        ws.cell(row=row, column=2).fill = HEADER_FILL
        ws.cell(row=row, column=1).border = CELL_BORDER
        ws.cell(row=row, column=2).border = CELL_BORDER
        row += 1
        econ = [
            ("PEM v1 (Base)", res["pem_v1"], '#,##0.00 "€"'),
            ("PEM v2 (Revisión)", res["pem_v2"], '#,##0.00 "€"'),
            ("Diferencia (€)", res["dif_pem"], '+#,##0.00 "€";-#,##0.00 "€";0.00 "€"'),
            ("Variación (%)", res["pct_pem"], "+0.00%;-0.00%;0.00%"),
        ]
        for label, val, nfmt in econ:
            c1 = ws.cell(row=row, column=1, value=label)
            c2 = ws.cell(row=row, column=2, value=val)
            c1.font = BOLD_FONT
            c2.font = BOLD_FONT
            c1.border = CELL_BORDER
            c2.border = CELL_BORDER
            c2.number_format = nfmt
            c2.alignment = Alignment(horizontal="right")
            row += 1
    elif resultado["tipo"] == "dxf":
        row += 1
        ws.cell(row=row, column=1, value="RESUMEN GEOMÉTRICO DXF").font = HEADER_FONT
        ws.cell(row=row, column=1).fill = HEADER_FILL
        ws.cell(row=row, column=2, value="VALOR").font = HEADER_FONT
        ws.cell(row=row, column=2).fill = HEADER_FILL
        ws.cell(row=row, column=1).border = CELL_BORDER
        ws.cell(row=row, column=2).border = CELL_BORDER
        row += 1
        geom = [
            ("Capas con cambios", res["capas_cambios"], "#,##0"),
            ("Bloques con cambios", res["bloques_cambios"], "#,##0"),
            ("Textos/etiquetas con cambios", res["textos_cambios"], "#,##0"),
            ("Longitud total v1 (m)", res["longitud_total_v1"], '#,##0.00 "m"'),
            ("Longitud total v2 (m)", res["longitud_total_v2"], '#,##0.00 "m"'),
            ("Δ Longitud total (m)", res["dif_longitud_total"], '+#,##0.00 "m";-#,##0.00 "m";0.00 "m"'),
            ("Área total v1 (m²)", res["area_total_v1"], '#,##0.00 "m²"'),
            ("Área total v2 (m²)", res["area_total_v2"], '#,##0.00 "m²"'),
            ("Δ Área total (m²)", res["dif_area_total"], '+#,##0.00 "m²";-#,##0.00 "m²";0.00 "m²"'),
        ]
        for label, val, nfmt in geom:
            c1 = ws.cell(row=row, column=1, value=label)
            c2 = ws.cell(row=row, column=2, value=val)
            c1.font = BOLD_FONT
            c2.font = NORMAL_FONT
            c1.border = CELL_BORDER
            c2.border = CELL_BORDER
            c2.number_format = nfmt
            c2.alignment = Alignment(horizontal="right")
            row += 1

    ws.column_dimensions["A"].width = 32
    ws.column_dimensions["B"].width = 58
    ws.column_dimensions["C"].width = 16


def _generar_texto_resumen(resultado: Dict[str, Any], fecha_str: str) -> str:
    res = resultado["resumen"]
    lineas = [
        "============================================================",
        f"INFORME COMPARATIVO DE REVISIONES ({resultado['tipo'].upper()})",
        "============================================================",
        f"Fecha:      {fecha_str}",
        f"Base (v1):  {resultado['v1_nombre']}",
        f"Revisión:   {resultado['v2_nombre']}",
        f"Tolerancia: {resultado['tolerancia']}",
    ]
    if resultado.get("hoja"):
        lineas.append(f"Hoja(s):    {resultado['hoja']}")
    lineas.extend([
        "",
        "RESUMEN DE CAMBIOS:",
        f"  - Registros comparados: {res['total_registros']}",
        f"  - AÑADIDOS:             {res['anadidos']}",
        f"  - ELIMINADOS:           {res['eliminados']}",
        f"  - MODIFICADOS:          {res['modificados']}",
        f"  - SIN CAMBIOS:          {res['sin_cambios']}",
    ])

    if res.get("tiene_importes"):
        lineas.extend([
            "",
            "BALANCE ECONÓMICO (PEM):",
            f"  - PEM v1:       {fmt_moneda(res['pem_v1'])}",
            f"  - PEM v2:       {fmt_moneda(res['pem_v2'])}",
            f"  - Diferencia:   {fmt_moneda(res['dif_pem'])}",
            f"  - Variación:    {fmt_pct(res['pct_pem'])}",
        ])

    if resultado["tipo"] == "bc3" and resultado.get("capitulos"):
        lineas.extend(["", "DESGLOSE POR CAPÍTULOS:"])
        for c in resultado["capitulos"]:
            lineas.append(
                f"  - [{c['estado']}] {c['codigo']} {c['descripcion']}: "
                f"{fmt_moneda(c['importe_v1'])} -> {fmt_moneda(c['importe_v2'])} "
                f"(Δ {fmt_moneda(c['dif_importe'])})"
            )

    if resultado["tipo"] == "dxf":
        lineas.extend([
            "",
            "RESUMEN GEOMÉTRICO DXF:",
            f"  - Capas con cambios:   {res['capas_cambios']}",
            f"  - Bloques con cambios: {res['bloques_cambios']}",
            f"  - Textos con cambios:  {res['textos_cambios']}",
            f"  - Longitud total:      {fmt_num(res['longitud_total_v1'], 2)} m -> {fmt_num(res['longitud_total_v2'], 2)} m (Δ {fmt_num(res['dif_longitud_total'], 2)} m)",
            f"  - Área total:          {fmt_num(res['area_total_v1'], 2)} m² -> {fmt_num(res['area_total_v2'], 2)} m² (Δ {fmt_num(res['dif_area_total'], 2)} m²)",
        ])

    cambios = resultado["solo_cambios"]
    if cambios:
        lineas.extend(["", f"DETALLE DE CAMBIOS ({min(len(cambios), 30)} de {len(cambios)}):"])
        for r in cambios[:30]:
            if resultado["tipo"] == "dxf":
                lineas.append(
                    f"  - [{r['estado']}] ({r['categoria']}) {r['codigo']} | "
                    f"v1: {r['valor_v1']} -> v2: {r['valor_v2']} | {r['campos_modificados']}"
                )
            else:
                desc = r.get("descripcion_v2") or r.get("descripcion_v1") or ""
                if len(desc) > 55:
                    desc = desc[:52] + "..."
                lineas.append(
                    f"  - [{r['estado']}] {r['codigo']} {desc} | "
                    f"ΔImp: {fmt_moneda(r.get('dif_importe'))} | {r['campos_modificados']}"
                )
        if len(cambios) > 30:
            lineas.append(f"  ... y {len(cambios) - 30} cambio(s) adicional(es) en el archivo Excel.")
    else:
        lineas.extend(["", "No se han detectado diferencias dentro de la tolerancia indicada."])

    lineas.append("")
    return "\n".join(lineas)


def exportar_salidas(resultado: Dict[str, Any], carpeta_salida: Path) -> Tuple[Path, Path]:
    carpeta_salida.mkdir(parents=True, exist_ok=True)
    stem1 = sanitizar_nombre_archivo(Path(resultado["v1"]).stem)
    stem2 = sanitizar_nombre_archivo(Path(resultado["v2"]).stem)
    base_name = f"Comparativa_{stem1}_vs_{stem2}"
    excel_path = carpeta_salida / f"{base_name}.xlsx"
    txt_path = carpeta_salida / f"Informe_{base_name}.txt"

    fecha_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    resultado["fecha"] = fecha_str

    wb = openpyxl.Workbook()
    ws_res = wb.active
    ws_res.title = "Resumen Ejecutivo"
    _escribir_resumen_ejecutivo(ws_res, resultado, fecha_str)

    tipo = resultado["tipo"]
    if tipo in ("bc3", "xlsx"):
        incluir_cap = tipo == "bc3"
        ws_sc = wb.create_sheet("Solo Cambios")
        h, rows_sc, fmts = _construir_filas_excel_presupuesto(resultado["solo_cambios"], incluir_cap)
        _estilizar_hoja_tabla(ws_sc, h, rows_sc, estado_col_idx=0, num_formats=fmts)

        ws_det = wb.create_sheet("Detalle Completo")
        h2, rows_det, fmts2 = _construir_filas_excel_presupuesto(resultado["filas"], incluir_cap)
        _estilizar_hoja_tabla(ws_det, h2, rows_det, estado_col_idx=0, num_formats=fmts2)

        if tipo == "bc3":
            ws_cap = wb.create_sheet("Resumen Capítulos")
            h_cap = ["Estado", "Código", "Descripción", "Importe v1", "Importe v2", "Δ Importe", "% Variación"]
            rows_cap = [
                [
                    c["estado"], c["codigo"], c["descripcion"],
                    c["importe_v1"], c["importe_v2"], c["dif_importe"], c["pct_importe"],
                ]
                for c in resultado.get("capitulos", [])
            ]
            fmts_cap = {
                3: '#,##0.00 "€"',
                4: '#,##0.00 "€"',
                5: '+#,##0.00 "€";-#,##0.00 "€";0.00 "€"',
                6: "+0.00%;-0.00%;0.00%",
            }
            _estilizar_hoja_tabla(ws_cap, h_cap, rows_cap, estado_col_idx=0, num_formats=fmts_cap)
    else:
        # DXF
        ws_sc = wb.create_sheet("Solo Cambios")
        h_sc = ["Estado", "Categoría", "Elemento", "Capa", "Detalle", "v1", "v2", "Diferencia", "Cambios"]
        rows_sc = [
            [
                r["estado"], r["categoria"], r["codigo"], r["capa"],
                r["descripcion"], r["valor_v1"], r["valor_v2"], r["diferencia"], r["campos_modificados"],
            ]
            for r in resultado["solo_cambios"]
        ]
        _estilizar_hoja_tabla(ws_sc, h_sc, rows_sc, estado_col_idx=0)

        ws_capas = wb.create_sheet("Cambios Capas")
        h_c = [
            "Estado", "Capa", "Ent. v1", "Ent. v2", "Δ Ent.",
            "Tipos v1", "Tipos v2",
            "Long. v1 (m)", "Long. v2 (m)", "Δ Long. (m)",
            "Área v1 (m²)", "Área v2 (m²)", "Δ Área (m²)",
            "Cambios",
        ]
        rows_c = [
            [
                r["estado"], r["capa"], r["entidades_v1"], r["entidades_v2"], r["dif_entidades"],
                r["tipos_v1"], r["tipos_v2"],
                r["longitud_v1"], r["longitud_v2"], r["dif_longitud"],
                r["area_v1"], r["area_v2"], r["dif_area"],
                r["campos_modificados"],
            ]
            for r in resultado["capas"]
        ]
        fmts_c = {
            2: "#,##0", 3: "#,##0", 4: "+#,##0;-#,##0;0",
            7: "#,##0.00", 8: "#,##0.00", 9: "+#,##0.00;-#,##0.00;0.00",
            10: "#,##0.00", 11: "#,##0.00", 12: "+#,##0.00;-#,##0.00;0.00",
        }
        _estilizar_hoja_tabla(ws_capas, h_c, rows_c, estado_col_idx=0, num_formats=fmts_c)

        ws_blq = wb.create_sheet("Cambios Bloques")
        h_b = ["Estado", "Nombre Bloque", "Capa", "Cant. v1", "Cant. v2", "Δ Cant.", "Cambios"]
        rows_b = [
            [r["estado"], r["nombre"], r["capa"], r["cantidad_v1"], r["cantidad_v2"], r["dif_cantidad"], r["campos_modificados"]]
            for r in resultado["bloques"]
        ]
        _estilizar_hoja_tabla(ws_blq, h_b, rows_b, estado_col_idx=0, num_formats={3: "#,##0", 4: "#,##0", 5: "+#,##0;-#,##0;0"})

        ws_txt = wb.create_sheet("Cambios Textos")
        h_t = ["Estado", "Texto / Etiqueta", "Capa", "Cant. v1", "Cant. v2", "Δ Cant.", "Cambios"]
        rows_t = [
            [r["estado"], r["texto"], r["capa"], r["cantidad_v1"], r["cantidad_v2"], r["dif_cantidad"], r["campos_modificados"]]
            for r in resultado["textos"]
        ]
        _estilizar_hoja_tabla(ws_txt, h_t, rows_t, estado_col_idx=0, num_formats={3: "#,##0", 4: "#,##0", 5: "+#,##0;-#,##0;0"})

    wb.save(str(excel_path))

    texto_resumen = _generar_texto_resumen(resultado, fecha_str)
    txt_path.write_text(texto_resumen, encoding="utf-8")

    resultado["archivo_excel"] = str(excel_path.resolve())
    resultado["archivo_txt"] = str(txt_path.resolve())
    resultado["texto_resumen"] = texto_resumen
    return excel_path, txt_path


# ---------------------------------------------------------------------------
# API principal reutilizable (Flask / scripts)
# ---------------------------------------------------------------------------
def comparar_archivos(
    v1: str | Path,
    v2: str | Path,
    tipo: str = "auto",
    hoja: Optional[str] = None,
    tolerancia: Optional[float] = None,
    carpeta_salida: str | Path = DEFAULT_SALIDA,
) -> Dict[str, Any]:
    v1_path = Path(v1).resolve()
    v2_path = Path(v2).resolve()
    if not v1_path.is_file():
        raise FileNotFoundError(f"No existe el archivo v1: {v1_path}")
    if not v2_path.is_file():
        raise FileNotFoundError(f"No existe el archivo v2: {v2_path}")

    tipo_res = detectar_tipo(v1_path, v2_path, tipo)
    if tolerancia is None:
        tol = DEFAULT_TOL_DXF if tipo_res == "dxf" else DEFAULT_TOL_PRESUPUESTO
    else:
        tol = float(tolerancia)

    if tipo_res == "bc3":
        resultado = comparar_bc3(v1_path, v2_path, tol)
    elif tipo_res == "xlsx":
        resultado = comparar_excel(v1_path, v2_path, tol, hoja=(hoja or None))
    elif tipo_res == "dxf":
        resultado = comparar_dxf(v1_path, v2_path, tol)
    else:
        raise ValueError(f"Tipo no soportado: {tipo_res}")

    out_dir = Path(carpeta_salida)
    exportar_salidas(resultado, out_dir)
    return resultado


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------
def main(argv: Optional[Sequence[str]] = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    parser = argparse.ArgumentParser(
        description="Comparador de Revisiones (v1 vs. v2) para Excel (.xlsx), BC3 (.bc3) y DXF (.dxf)."
    )
    parser.add_argument("v1", help="Ruta al archivo base v1")
    parser.add_argument("v2", help="Ruta al archivo revisado v2")
    parser.add_argument(
        "--tipo",
        choices=("auto", "xlsx", "bc3", "dxf"),
        default="auto",
        help="Formato de archivo (por defecto: auto según extensión)",
    )
    parser.add_argument(
        "--hoja",
        default=None,
        help="Nombre de hoja concreta para archivos .xlsx (opcional)",
    )
    parser.add_argument(
        "--tolerancia",
        type=float,
        default=None,
        help="Tolerancia numérica (defecto: 0.001 en presupuestos, 0.01 en DXF)",
    )
    parser.add_argument(
        "--salida",
        default=DEFAULT_SALIDA,
        help=f"Carpeta de salida (por defecto: {DEFAULT_SALIDA})",
    )
    args = parser.parse_args(argv)

    try:
        resultado = comparar_archivos(
            v1=args.v1,
            v2=args.v2,
            tipo=args.tipo,
            hoja=args.hoja,
            tolerancia=args.tolerancia,
            carpeta_salida=args.salida,
        )
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1

    print(resultado["texto_resumen"])
    print(f"Excel generado: {resultado['archivo_excel']}")
    print(f"Informe TXT:    {resultado['archivo_txt']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
