#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Generador de anejo de trazado de tubería desde archivo DXF.

Lee directamente un archivo DXF mediante ``ezdxf``:
  - Topografía:
      * C-TOPO-MAJR (LWPOLYLINE): cota desde la propiedad ``elevation``.
      * Contour_Line_Minor (POLYLINE 3D): coordenada Z de cada vértice.
      * Ignora cualquier vértice o entidad con cota Z <= 0.
  - Eje de la tubería:
      * Capa indicada (por defecto ``C-ROAD``, con respaldo automático a
        ``C-ALINEACIONES_Linea`` si ``C-ROAD`` está vacía).
      * Admite polilíneas (LWPOLYLINE / POLYLINE) o tramos descompuestos
        (LINE / ARC) que se encadenan automáticamente.
      * Si se indican coordenadas de inicio (--inicio-x, --inicio-y), alinea el
        PK 0+000.00 en el extremo o vértice correspondiente (descartando colas
        replegadas previas si las hubiera).

Genera en ``salidas/perfil longitudinal/``:
  - perfil_longitudinal_DN{DN}.png (con guitarra inferior)
  - perfil_longitudinal_DN{DN}.dxf
  - resumen_trazado_DN{DN}.xlsx
  - anejo_trazado_DN{DN}.docx (tipografía Arial 11 pt, color negro #000000)
"""

from __future__ import annotations

import argparse
import math
import os
from collections import Counter
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Tuple

import ezdxf
from ezdxf.enums import TextEntityAlignment
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from scipy.interpolate import LinearNDInterpolator, NearestNDInterpolator
from scipy.signal import find_peaks
from scipy.spatial import cKDTree


COLOR_NEGRO = RGBColor(0x00, 0x00, 0x00)
COLOR_FONDO_CABECERA = "E6E6E6"
COLOR_BORDE = "000000"
EXAGERACION_V_DXF = 10.0


@dataclass
class VerticeEje:
    indice: int
    pk: float
    x: float
    y: float
    z_terreno: float
    z_rasante: float
    profundidad: float
    recubrimiento: float
    long_2d_tramo: float
    long_3d_tramo: float
    angulo_deflexion_deg: float
    tipo_codo: str


@dataclass
class EstacionPerfil:
    pk: float
    x: float
    y: float
    z_terreno: float
    z_rasante: float
    z_clave: float
    recubrimiento: float
    profundidad: float
    pendiente_pct: float


@dataclass
class PuntoSingular:
    pk: float
    x: float
    y: float
    z_terreno: float
    z_rasante: float
    tipo: str
    detalle: str


def formatear_pk(pk_m: float) -> str:
    """Formatea un PK en metros como K+MMM.MM (ej. 1+250.00)."""
    km = int(pk_m // 1000)
    m = pk_m - km * 1000.0
    return f"{km}+{m:06.2f}"


def formatear_pk_corto(pk_m: float) -> str:
    """Formatea un PK en metros sin decimales (ej. 1+250)."""
    km = int(round(pk_m) // 1000)
    m = int(round(pk_m)) % 1000
    return f"{km}+{m:03d}"


def discretizar_bulge(
    p1: Tuple[float, float], p2: Tuple[float, float], bulge: float, paso_m: float = 2.0
) -> List[Tuple[float, float]]:
    """Convierte un segmento con bulge de LWPOLYLINE en puntos intermedios."""
    if abs(bulge) < 1e-9:
        return [p2]
    x1, y1 = p1
    x2, y2 = p2
    dx = x2 - x1
    dy = y2 - y1
    chord = math.hypot(dx, dy)
    if chord < 1e-9:
        return [p2]
    theta = 4.0 * math.atan(abs(bulge))
    r = chord / (2.0 * math.sin(theta / 2.0))
    arc_len = r * theta
    n_seg = max(4, int(math.ceil(arc_len / paso_m)))

    # Centro del arco
    mx, my = (x1 + x2) / 2.0, (y1 + y2) / 2.0
    sagitta = abs(bulge) * chord / 2.0
    d_center = r - sagitta
    nx, ny = -dy / chord, dx / chord
    sign = 1.0 if bulge > 0 else -1.0
    # Si |bulge| > 1 el centro está al otro lado
    if abs(bulge) > 1.0:
        sign = -sign
    cx = mx + sign * d_center * nx
    cy = my + sign * d_center * ny

    a1 = math.atan2(y1 - cy, x1 - cx)
    a2 = math.atan2(y2 - cy, x2 - cx)
    if bulge > 0:
        while a2 <= a1:
            a2 += 2.0 * math.pi
    else:
        while a2 >= a1:
            a2 -= 2.0 * math.pi

    pts: List[Tuple[float, float]] = []
    for k in range(1, n_seg + 1):
        t = k / n_seg
        ang = a1 + t * (a2 - a1)
        pts.append((cx + r * math.cos(ang), cy + r * math.sin(ang)))
    pts[-1] = p2
    return pts


def encadenar_segmentos(
    tramos: List[List[Tuple[float, float]]],
    inicio_xy: Optional[Tuple[float, float]] = None,
    tol_m: float = 0.5,
) -> List[Tuple[float, float]]:
    """Encadena múltiples tramos (polilíneas/líneas/arcos) en una única polilínea continua."""
    if not tramos:
        return []
    restantes = [list(t) for t in tramos if len(t) >= 2]
    if not restantes:
        return []

    # Elegir tramo inicial cercano a inicio_xy si se especifica
    if inicio_xy is not None:
        ix, iy = inicio_xy
        mejor_idx = 0
        mejor_dist = float("inf")
        invertir = False
        for idx, tr in enumerate(restantes):
            d_ini = math.hypot(tr[0][0] - ix, tr[0][1] - iy)
            d_fin = math.hypot(tr[-1][0] - ix, tr[-1][1] - iy)
            if d_ini < mejor_dist:
                mejor_dist = d_ini
                mejor_idx = idx
                invertir = False
            if d_fin < mejor_dist:
                mejor_dist = d_fin
                mejor_idx = idx
                invertir = True
        cadena = restantes.pop(mejor_idx)
        if invertir:
            cadena.reverse()
    else:
        cadena = restantes.pop(0)

    while restantes:
        fin_x, fin_y = cadena[-1]
        mejor_idx = -1
        mejor_dist = float("inf")
        invertir = False
        for idx, tr in enumerate(restantes):
            d1 = math.hypot(tr[0][0] - fin_x, tr[0][1] - fin_y)
            d2 = math.hypot(tr[-1][0] - fin_x, tr[-1][1] - fin_y)
            if d1 < mejor_dist:
                mejor_dist = d1
                mejor_idx = idx
                invertir = False
            if d2 < mejor_dist:
                mejor_dist = d2
                mejor_idx = idx
                invertir = True
        if mejor_idx < 0:
            break
        if mejor_dist > tol_m and len(restantes) == 1:
            # Aceptar último tramo aunque haya pequeño salto
            pass
        siguiente = restantes.pop(mejor_idx)
        if invertir:
            siguiente.reverse()
        if math.hypot(siguiente[0][0] - fin_x, siguiente[0][1] - fin_y) <= tol_m:
            cadena.extend(siguiente[1:])
        else:
            cadena.extend(siguiente)

    return cadena


def extraer_eje_dxf(
    msp,
    capa_eje: str,
    inicio_xy: Optional[Tuple[float, float]] = None,
) -> Tuple[np.ndarray, str]:
    """Extrae y encadena el eje de la tubería desde el DXF."""
    capas_disponibles = {e.dxf.layer for e in msp}
    capa_usada = capa_eje
    entidades = [e for e in msp if e.dxf.layer == capa_eje]

    if not entidades and capa_eje == "C-ROAD":
        if "C-ALINEACIONES_Linea" in capas_disponibles:
            capa_usada = "C-ALINEACIONES_Linea"
            entidades = [e for e in msp if e.dxf.layer == capa_usada]
        elif "C-ROAD-CNTR-N" in capas_disponibles:
            capa_usada = "C-ROAD-CNTR-N"
            entidades = [e for e in msp if e.dxf.layer == capa_usada]

    if not entidades:
        raise ValueError(
            f"No se encontraron entidades en la capa '{capa_eje}' ni en capas de respaldo."
        )

    tramos: List[List[Tuple[float, float]]] = []
    for e in entidades:
        t = e.dxftype()
        if t == "LINE":
            p1 = (float(e.dxf.start.x), float(e.dxf.start.y))
            p2 = (float(e.dxf.end.x), float(e.dxf.end.y))
            if math.hypot(p2[0] - p1[0], p2[1] - p1[1]) > 1e-6:
                tramos.append([p1, p2])
        elif t == "ARC":
            cx, cy = float(e.dxf.center.x), float(e.dxf.center.y)
            r = float(e.dxf.radius)
            a1 = math.radians(e.dxf.start_angle)
            a2 = math.radians(e.dxf.end_angle)
            while a2 <= a1:
                a2 += 2.0 * math.pi
            n_seg = max(8, int(math.ceil(r * (a2 - a1) / 2.0)))
            pts = [
                (
                    cx + r * math.cos(a1 + (k / n_seg) * (a2 - a1)),
                    cy + r * math.sin(a1 + (k / n_seg) * (a2 - a1)),
                )
                for k in range(n_seg + 1)
            ]
            tramos.append(pts)
        elif t == "LWPOLYLINE":
            raw = list(e.get_points("xyb"))
            if len(raw) >= 2:
                pts = [(float(raw[0][0]), float(raw[0][1]))]
                for i in range(len(raw) - 1):
                    p1 = (float(raw[i][0]), float(raw[i][1]))
                    p2 = (float(raw[i + 1][0]), float(raw[i + 1][1]))
                    pts.extend(discretizar_bulge(p1, p2, float(raw[i][2])))
                tramos.append(pts)
        elif t == "POLYLINE":
            pts = [(float(v.dxf.location.x), float(v.dxf.location.y)) for v in e.vertices]
            if len(pts) >= 2:
                tramos.append(pts)

    if len(tramos) == 1:
        cadena = tramos[0]
    else:
        cadena = encadenar_segmentos(tramos, inicio_xy=inicio_xy)

    if not cadena or len(cadena) < 2:
        raise ValueError(f"La capa '{capa_usada}' no contiene geometría válida para el eje.")

    # Si se especificó punto de inicio y coincide con un vértice interior (caso de cola replegada)
    # o está más cerca del final que del principio, ajustar el punto de partida.
    if inicio_xy is not None:
        ix, iy = inicio_xy
        dists = [math.hypot(px - ix, py - iy) for px, py in cadena]
        idx_min = int(np.argmin(dists))
        if dists[idx_min] < 5.0:
            if idx_min == len(cadena) - 1:
                cadena.reverse()
            elif 0 < idx_min < len(cadena) - 1:
                # Comprobar cuál rama desde idx_min es la principal (mayor longitud)
                rama_adelante = cadena[idx_min:]
                rama_atras = list(reversed(cadena[: idx_min + 1]))
                len_ad = sum(
                    math.hypot(rama_adelante[k + 1][0] - rama_adelante[k][0], rama_adelante[k + 1][1] - rama_adelante[k][1])
                    for k in range(len(rama_adelante) - 1)
                )
                len_at = sum(
                    math.hypot(rama_atras[k + 1][0] - rama_atras[k][0], rama_atras[k + 1][1] - rama_atras[k][1])
                    for k in range(len(rama_atras) - 1)
                )
                cadena = rama_adelante if len_ad >= len_at else rama_atras

    # Eliminar vértices duplicados consecutivos
    limpia: List[Tuple[float, float]] = [cadena[0]]
    for pt in cadena[1:]:
        if math.hypot(pt[0] - limpia[-1][0], pt[1] - limpia[-1][1]) > 1e-4:
            limpia.append(pt)

    return np.array(limpia, dtype=np.float64), capa_usada


def extraer_topografia_dxf(
    msp,
    capa_mayor: str = "C-TOPO-MAJR",
    capa_menor: str = "Contour_Line_Minor",
) -> Tuple[np.ndarray, Dict[str, int]]:
    """Extrae puntos XYZ de topografía ignorando Z <= 0 y artefactos locales."""
    puntos_mayor: List[Tuple[float, float, float]] = []
    puntos_menor: List[Tuple[float, float, float]] = []
    stats = {
        "entidades_mayor_validas": 0,
        "entidades_mayor_ignoradas": 0,
        "entidades_mayor_artefactos": 0,
        "entidades_menor": 0,
        "vertices_menor_validos": 0,
        "vertices_menor_ignorados": 0,
    }

    for e in msp:
        layer = e.dxf.layer
        t = e.dxftype()
        if layer == capa_mayor:
            if t == "LWPOLYLINE":
                elev = float(e.dxf.elevation)
                if elev <= 0.0:
                    stats["entidades_mayor_ignoradas"] += 1
                    continue
                pts_xy = list(e.get_points("xy"))
                if len(pts_xy) < 2:
                    stats["entidades_mayor_artefactos"] += 1
                    continue
                xs = [p[0] for p in pts_xy]
                ys = [p[1] for p in pts_xy]
                diag = math.hypot(max(xs) - min(xs), max(ys) - min(ys))
                if diag < 15.0:
                    # Símbolos, textos explotados o marcas de estación sobre la capa
                    stats["entidades_mayor_artefactos"] += 1
                    continue
                stats["entidades_mayor_validas"] += 1
                for x, y in pts_xy:
                    puntos_mayor.append((float(x), float(y), elev))
            elif t == "POLYLINE":
                for v in e.vertices:
                    loc = v.dxf.location
                    if loc.z <= 0.0:
                        continue
                    puntos_mayor.append((float(loc.x), float(loc.y), float(loc.z)))
        elif layer == capa_menor:
            if t == "POLYLINE":
                stats["entidades_menor"] += 1
                for v in e.vertices:
                    loc = v.dxf.location
                    if loc.z <= 0.0:
                        stats["vertices_menor_ignorados"] += 1
                        continue
                    stats["vertices_menor_validos"] += 1
                    puntos_menor.append((float(loc.x), float(loc.y), float(loc.z)))
            elif t == "LWPOLYLINE":
                elev = float(e.dxf.elevation)
                if elev <= 0.0:
                    continue
                for x, y in e.get_points("xy"):
                    puntos_menor.append((float(x), float(y), elev))

    # Filtrar puntos de capa mayor inconsistentes con la nube densa 3D (Contour_Line_Minor)
    if puntos_menor and puntos_mayor:
        arr_menor = np.array(puntos_menor, dtype=np.float64)
        arr_mayor = np.array(puntos_mayor, dtype=np.float64)
        tree_menor = cKDTree(arr_menor[:, :2])
        dist, idx = tree_menor.query(arr_mayor[:, :2], k=1)
        # Curvas maestras reales no deben diferir más de 5 m de la curva secundaria más cercana
        mask_valido = (dist > 100.0) | (np.abs(arr_mayor[:, 2] - arr_menor[idx, 2]) <= 5.0)
        arr_mayor_filtrado = arr_mayor[mask_valido]
        stats["puntos_mayor_descartados_consistencia"] = int(np.sum(~mask_valido))
        puntos_totales = np.vstack([arr_menor, arr_mayor_filtrado]) if len(arr_mayor_filtrado) else arr_menor
    elif puntos_menor:
        puntos_totales = np.array(puntos_menor, dtype=np.float64)
    elif puntos_mayor:
        puntos_totales = np.array(puntos_mayor, dtype=np.float64)
    else:
        raise ValueError("No se encontraron puntos topográficos válidos con Z > 0.")

    return puntos_totales, stats


def filtrar_corredor_topografia(
    topo_xyz: np.ndarray,
    axis_pts: np.ndarray,
    ancho_corredor_m: float = 80.0,
) -> np.ndarray:
    """Filtra puntos topográficos dentro de un corredor cercano al eje."""
    diffs = np.diff(axis_pts, axis=0)
    pks = np.concatenate([[0.0], np.cumsum(np.hypot(diffs[:, 0], diffs[:, 1]))])
    pks_m = np.arange(0.0, pks[-1] + 1.0, 5.0)
    ax_x = np.interp(pks_m, pks, axis_pts[:, 0])
    ax_y = np.interp(pks_m, pks, axis_pts[:, 1])
    tree_eje = cKDTree(np.column_stack([ax_x, ax_y]))
    dists, _ = tree_eje.query(topo_xyz[:, :2], k=1)
    corredor = topo_xyz[dists <= ancho_corredor_m]
    if len(corredor) < 10:
        return topo_xyz
    return corredor


def interpolar_cota_terreno(
    xy: np.ndarray, topo_corredor: np.ndarray
) -> np.ndarray:
    """Interpolación lineal continua (TIN) con respaldo nearest solo fuera de la envolvente."""
    pts_xy = topo_corredor[:, :2]
    z_vals = topo_corredor[:, 2]
    lin_interp = LinearNDInterpolator(pts_xy, z_vals)
    z_out = lin_interp(xy)
    mask_nan = np.isnan(z_out)
    if np.any(mask_nan):
        near_interp = NearestNDInterpolator(pts_xy, z_vals)
        z_out[mask_nan] = near_interp(xy[mask_nan])
    return z_out


def calcular_rasante_paralela(
    pks_finos: np.ndarray,
    z_terreno_fino: np.ndarray,
    diametro_m: float,
    recubrimiento_min_m: float,
) -> Tuple[np.ndarray, np.ndarray, np.ndarray]:
    """Calcula la rasante de solera paralela al terreno a profundidad constante
    (diametro_m + recubrimiento_min_m = 1.60 m para DN600 y recubrimiento 1.00 m)."""
    prof_objetivo = recubrimiento_min_m + diametro_m
    z_ras_fino = z_terreno_fino - prof_objetivo
    return pks_finos, z_ras_fino, z_ras_fino


def clasificar_codo_comercial(angulo_deg: float) -> str:
    """Clasifica el ángulo de deflexión en planta según piezas comerciales habituales."""
    if angulo_deg < 2.0:
        return "Alineación recta / deflexión en junta (<2°)"
    if angulo_deg <= 11.25:
        return "Codo 11°15' (11.25°)"
    if angulo_deg <= 22.5:
        return "Codo 22°30' (22.5°)"
    if angulo_deg <= 45.0:
        return "Codo 45°"
    if angulo_deg <= 93.0:
        return "Codo 90°"
    return f"Pieza especial ({angulo_deg:.1f}°)"


def generar_perfil_png(
    ruta_png: Path,
    pks_finos: np.ndarray,
    z_terr_fino: np.ndarray,
    z_ras_fino: np.ndarray,
    diametro_m: float,
    dn_mm: int,
    long_2d: float,
    long_3d: float,
) -> None:
    """Genera el gráfico de perfil longitudinal con guitarra inferior de 5 filas."""
    plt.rcParams["font.family"] = "sans-serif"
    plt.rcParams["font.sans-serif"] = ["Arial", "DejaVu Sans"]

    fig = plt.figure(figsize=(16, 9), dpi=220)
    gs = fig.add_gridspec(2, 1, height_ratios=[3.2, 1.35], hspace=0.06)

    ax = fig.add_subplot(gs[0])
    ax_g = fig.add_subplot(gs[1], sharex=ax)

    # Curvas principales
    ax.plot(pks_finos, z_terr_fino, color="#6B4423", linewidth=1.6, label="Cota terreno")
    ax.fill_between(
        pks_finos,
        z_terr_fino,
        z_ras_fino,
        color="#D9C3A3",
        alpha=0.28,
        label="Excavación en zanja",
    )
    ax.plot(
        pks_finos,
        z_ras_fino,
        color="#0055A4",
        linewidth=1.8,
        label=f"Cota rasante (solera DN {dn_mm})",
    )
    ax.plot(
        pks_finos,
        z_ras_fino + diametro_m,
        color="#0099CC",
        linewidth=0.9,
        linestyle="--",
        label=f"Cota clave tubería (DN {dn_mm})",
    )

    ax.set_title(
        f"PERFIL LONGITUDINAL DEL TRAZADO - TUBERÍA DN {dn_mm} mm  "
        f"(L2D = {long_2d:.2f} m | L3D = {long_3d:.2f} m)",
        fontsize=12,
        fontweight="bold",
        pad=12,
    )
    ax.set_ylabel("Cota (m)", fontsize=10, fontweight="bold")
    ax.grid(True, which="both", linestyle=":", linewidth=0.6, alpha=0.7)
    ax.legend(loc="upper left", fontsize=9, frameon=True)
    ax.set_xlim(0, pks_finos[-1])
    z_min = float(np.min(z_ras_fino)) - 5.0
    z_max = float(np.max(z_terr_fino)) + 8.0
    ax.set_ylim(z_min, z_max)
    plt.setp(ax.get_xticklabels(), visible=False)

    # Guitarra inferior: estaciones cada 500 m (+ final) para lectura limpia en 6 km
    paso_guitarra = 500.0
    pks_g = list(np.arange(0.0, pks_finos[-1], paso_guitarra))
    if pks_finos[-1] - pks_g[-1] > 120.0:
        pks_g.append(float(pks_finos[-1]))
    else:
        pks_g[-1] = float(pks_finos[-1])

    ax_g.set_xlim(0, pks_finos[-1])
    ax_g.set_ylim(0, 5)
    ax_g.axis("off")

    # Dibujar rejilla de guitarra
    etiquetas_filas = [
        "PK",
        "Cota terreno (m)",
        "Cota rasante (m)",
        "Prof. excav. (m)",
        "Pendiente (%)",
    ]
    x_izq_etq = -pks_finos[-1] * 0.115
    for r in range(6):
        ax_g.plot([x_izq_etq, pks_finos[-1]], [r, r], color="#000000", linewidth=0.8, clip_on=False)
    ax_g.plot([x_izq_etq, x_izq_etq], [0, 5], color="#000000", linewidth=0.8, clip_on=False)
    ax_g.plot([0, 0], [0, 5], color="#000000", linewidth=0.8)
    ax_g.plot([pks_finos[-1], pks_finos[-1]], [0, 5], color="#000000", linewidth=0.8)

    for idx_f, nombre in enumerate(etiquetas_filas):
        y_centro = 4.5 - idx_f
        ax_g.text(
            x_izq_etq + pks_finos[-1] * 0.006,
            y_centro,
            nombre,
            va="center",
            ha="left",
            fontsize=8.5,
            fontweight="bold",
            clip_on=False,
        )

    for idx_pk, pk_val in enumerate(pks_g):
        zt = float(np.interp(pk_val, pks_finos, z_terr_fino))
        zr = float(np.interp(pk_val, pks_finos, z_ras_fino))
        prof = zt - zr
        if idx_pk == 0:
            pend_txt = "—"
        else:
            pk_prev = pks_g[idx_pk - 1]
            zr_prev = float(np.interp(pk_prev, pks_finos, z_ras_fino))
            pend = 100.0 * (zr - zr_prev) / max(1e-6, pk_val - pk_prev)
            pend_txt = f"{pend:+.2f}%"

        ax_g.plot([pk_val, pk_val], [0, 5], color="#888888", linestyle="--", linewidth=0.5)
        ha_align = "left" if idx_pk == 0 else ("right" if idx_pk == len(pks_g) - 1 else "center")
        x_txt = pk_val + (25.0 if idx_pk == 0 else (-25.0 if idx_pk == len(pks_g) - 1 else 0.0))

        valores = [
            formatear_pk_corto(pk_val),
            f"{zt:.2f}",
            f"{zr:.2f}",
            f"{prof:.2f}",
            pend_txt,
        ]
        for idx_f, val in enumerate(valores):
            ax_g.text(
                x_txt,
                4.5 - idx_f,
                val,
                va="center",
                ha=ha_align,
                fontsize=7.8,
                color="#000000",
            )

    fig.subplots_adjust(left=0.14, right=0.98, top=0.93, bottom=0.04)
    ruta_png.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(ruta_png, dpi=220)
    plt.close(fig)


def generar_perfil_dxf(
    ruta_dxf: Path,
    pks_finos: np.ndarray,
    z_terr_fino: np.ndarray,
    z_ras_fino: np.ndarray,
    singulares: Sequence[PuntoSingular],
    diametro_m: float,
    dn_mm: int,
    long_2d: float,
    long_3d: float,
    escala_h: float = 1.0,
    exageracion_v: float = EXAGERACION_V_DXF,
    paso_guitarra_m: float = 500.0,
) -> None:
    """Genera un archivo DXF (R2010) del perfil longitudinal con exageración vertical 10x."""
    doc = ezdxf.new("R2010", setup=True)
    msp = doc.modelspace()

    # Capas estándar separadas
    capas_cfg = [
        ("PERFIL_TERRENO", 34, "Continuous"),
        ("PERFIL_RASANTE_SOLERA", 5, "Continuous"),
        ("PERFIL_CLAVE_TUBERIA", 4, "DASHED"),
        ("PERFIL_REJILLA", 9, "DASHED"),
        ("PERFIL_GUITARRA", 7, "Continuous"),
        ("PERFIL_SINGULARES", 1, "Continuous"),
        ("PERFIL_TEXTOS", 7, "Continuous"),
    ]
    for nombre, color, ltype in capas_cfg:
        if nombre not in doc.layers:
            doc.layers.add(nombre, color=color, linetype=ltype)
        else:
            lyr = doc.layers.get(nombre)
            lyr.color = color
            lyr.dxf.linetype = ltype

    # Coordenadas CAD con exageración vertical (10x por defecto -> H=1:1000 / V=1:100)
    z_min_data = float(np.min(z_ras_fino))
    z_max_data = float(np.max(z_terr_fino))
    z_base = math.floor((z_min_data - 5.0) / 20.0) * 20.0
    z_top = math.ceil((z_max_data + 10.0) / 20.0) * 20.0

    x_total = long_2d * escala_h
    y_top = (z_top - z_base) * exageracion_v

    def to_xy(pk_arr: np.ndarray, z_arr: np.ndarray) -> List[Tuple[float, float]]:
        return [(float(p * escala_h), float((z - z_base) * exageracion_v)) for p, z in zip(pk_arr, z_arr)]

    # 1. Rejilla horizontal (cada 20 m de cota) y vertical (cada 500 m)
    z_grid = np.arange(z_base, z_top + 0.1, 20.0)
    for zg in z_grid:
        yg = (zg - z_base) * exageracion_v
        msp.add_line((0.0, yg), (x_total, yg), dxfattribs={"layer": "PERFIL_REJILLA", "linetype": "DASHED"})
        msp.add_text(
            f"{zg:.0f}",
            height=22.0,
            dxfattribs={"layer": "PERFIL_TEXTOS"},
        ).set_placement((-30.0, yg), align=TextEntityAlignment.MIDDLE_RIGHT)

    pks_g = list(np.arange(0.0, long_2d, paso_guitarra_m))
    if long_2d - pks_g[-1] > 120.0:
        pks_g.append(float(long_2d))
    else:
        pks_g[-1] = float(long_2d)

    for pkg in pks_g:
        xg = pkg * escala_h
        msp.add_line((xg, 0.0), (xg, y_top), dxfattribs={"layer": "PERFIL_REJILLA", "linetype": "DASHED"})

    # Marco del perfil
    msp.add_lwpolyline(
        [(0.0, 0.0), (x_total, 0.0), (x_total, y_top), (0.0, y_top)],
        close=True,
        dxfattribs={"layer": "PERFIL_GUITARRA"},
    )

    # 2. Polilíneas del perfil (terreno, rasante de solera y clave = solera + DN)
    msp.add_lwpolyline(
        to_xy(pks_finos, z_terr_fino),
        dxfattribs={"layer": "PERFIL_TERRENO"},
    )
    msp.add_lwpolyline(
        to_xy(pks_finos, z_ras_fino),
        dxfattribs={"layer": "PERFIL_RASANTE_SOLERA"},
    )
    msp.add_lwpolyline(
        to_xy(pks_finos, z_ras_fino + diametro_m),
        dxfattribs={"layer": "PERFIL_CLAVE_TUBERIA", "linetype": "DASHED"},
    )

    # 3. Guitarra inferior (5 filas debajo de y=0, alineada con X en cada PK)
    gap_g = 40.0
    row_h = 65.0
    n_rows = 5
    y_g_top = -gap_g
    y_g_bot = y_g_top - n_rows * row_h
    x_izq_etq = -850.0 * escala_h

    for r in range(n_rows + 1):
        yr = y_g_top - r * row_h
        msp.add_line((x_izq_etq, yr), (x_total, yr), dxfattribs={"layer": "PERFIL_GUITARRA"})
    msp.add_line((x_izq_etq, y_g_top), (x_izq_etq, y_g_bot), dxfattribs={"layer": "PERFIL_GUITARRA"})
    msp.add_line((0.0, y_g_top), (0.0, y_g_bot), dxfattribs={"layer": "PERFIL_GUITARRA"})
    msp.add_line((x_total, y_g_top), (x_total, y_g_bot), dxfattribs={"layer": "PERFIL_GUITARRA"})

    etiquetas_filas = [
        "PK",
        "Cota terreno (m)",
        "Cota rasante (m)",
        "Prof. excav. (m)",
        "Pendiente (%)",
    ]
    for idx_f, nombre in enumerate(etiquetas_filas):
        yc = y_g_top - (idx_f + 0.5) * row_h
        msp.add_text(
            nombre,
            height=20.0,
            dxfattribs={"layer": "PERFIL_GUITARRA"},
        ).set_placement((x_izq_etq + 25.0, yc), align=TextEntityAlignment.MIDDLE_LEFT)

    for idx_pk, pk_val in enumerate(pks_g):
        xg = pk_val * escala_h
        zt = float(np.interp(pk_val, pks_finos, z_terr_fino))
        zr = float(np.interp(pk_val, pks_finos, z_ras_fino))
        prof = zt - zr
        if idx_pk == 0:
            pend_txt = "-"
        else:
            pk_prev = pks_g[idx_pk - 1]
            zr_prev = float(np.interp(pk_prev, pks_finos, z_ras_fino))
            pend = 100.0 * (zr - zr_prev) / max(1e-6, pk_val - pk_prev)
            pend_txt = f"{pend:+.2f}%"

        if 0 < idx_pk < len(pks_g) - 1:
            msp.add_line(
                (xg, y_g_top),
                (xg, y_g_bot),
                dxfattribs={"layer": "PERFIL_REJILLA", "linetype": "DASHED"},
            )

        if idx_pk == 0:
            align = TextEntityAlignment.MIDDLE_LEFT
            x_txt = xg + 20.0
        elif idx_pk == len(pks_g) - 1:
            align = TextEntityAlignment.MIDDLE_RIGHT
            x_txt = xg - 20.0
        else:
            align = TextEntityAlignment.MIDDLE_CENTER
            x_txt = xg

        valores = [
            formatear_pk_corto(pk_val),
            f"{zt:.2f}",
            f"{zr:.2f}",
            f"{prof:.2f}",
            pend_txt,
        ]
        for idx_f, val in enumerate(valores):
            yc = y_g_top - (idx_f + 0.5) * row_h
            msp.add_text(
                val,
                height=18.0,
                dxfattribs={"layer": "PERFIL_GUITARRA"},
            ).set_placement((x_txt, yc), align=align)

    # 4. Puntos singulares filtrados (ventosas, desagües y codos >= 22°30')
    sing_dxf = [
        s
        for s in singulares
        if s.tipo != "Vértice en planta"
        or "Codo 22°30'" in s.detalle
        or "Codo 45°" in s.detalle
        or "Codo 90°" in s.detalle
        or "Pieza especial" in s.detalle
    ]
    for idx_s, ps in enumerate(sing_dxf):
        xs = ps.pk * escala_h
        yr = (ps.z_rasante - z_base) * exageracion_v
        yt = (ps.z_terreno - z_base) * exageracion_v
        offset = 55.0 + (idx_s % 3) * 45.0
        y_mark = yt + offset
        if ps.tipo == "Punto bajo (Desagüe)":
            color_s = 3  # verde
            etq = f"DES {formatear_pk_corto(ps.pk)}"
        elif ps.tipo == "Punto alto (Ventosa)":
            color_s = 1  # rojo
            etq = f"VENT {formatear_pk_corto(ps.pk)}"
        else:
            color_s = 1  # rojo para codos principales
            etq = f"CODO {formatear_pk_corto(ps.pk)}"

        msp.add_line((xs, yr), (xs, y_mark), dxfattribs={"layer": "PERFIL_SINGULARES", "color": color_s})
        msp.add_text(
            etq,
            height=15.0,
            dxfattribs={"layer": "PERFIL_SINGULARES", "color": color_s, "rotation": 90.0},
        ).set_placement((xs - 5.0, y_mark + 8.0), align=TextEntityAlignment.BOTTOM_LEFT)

    # 5. Título, eje Y, leyenda y cajetín inferior
    msp.add_text(
        f"PERFIL LONGITUDINAL DEL TRAZADO - TUBERIA DN {dn_mm} mm (L2D = {long_2d:.2f} m | L3D = {long_3d:.2f} m)",
        height=46.0,
        dxfattribs={"layer": "PERFIL_TEXTOS"},
    ).set_placement((x_total * 0.5, y_top + 115.0), align=TextEntityAlignment.MIDDLE_CENTER)

    msp.add_text(
        f"ESCALA H=1:1000 | V=1:100 (Exageracion V: {exageracion_v:g}x)",
        height=28.0,
        dxfattribs={"layer": "PERFIL_TEXTOS"},
    ).set_placement((x_total * 0.5, y_top + 55.0), align=TextEntityAlignment.MIDDLE_CENTER)

    msp.add_text(
        "Cota (m)",
        height=26.0,
        dxfattribs={"layer": "PERFIL_TEXTOS", "rotation": 90.0},
    ).set_placement((-180.0, y_top * 0.5), align=TextEntityAlignment.MIDDLE_CENTER)

    # Leyenda superior izquierda
    ley_x = 100.0
    ley_y0 = y_top - 45.0
    items_ley = [
        ("Cota terreno natural", "PERFIL_TERRENO", 34, "Continuous"),
        (f"Cota rasante solera DN {dn_mm}", "PERFIL_RASANTE_SOLERA", 5, "Continuous"),
        (f"Cota clave tuberia DN {dn_mm}", "PERFIL_CLAVE_TUBERIA", 4, "DASHED"),
        ("Ventosas / Codos principales", "PERFIL_SINGULARES", 1, "Continuous"),
        ("Desagues", "PERFIL_SINGULARES", 3, "Continuous"),
    ]
    for k, (lbl, lyr, col, lt) in enumerate(items_ley):
        yk = ley_y0 - k * 38.0
        msp.add_line((ley_x, yk), (ley_x + 130.0, yk), dxfattribs={"layer": lyr, "color": col, "linetype": lt})
        msp.add_text(lbl, height=18.0, dxfattribs={"layer": "PERFIL_TEXTOS"}).set_placement(
            (ley_x + 150.0, yk), align=TextEntityAlignment.MIDDLE_LEFT
        )

    # Cajetín inferior
    y_caj_top = y_g_bot - 50.0
    y_caj_bot = y_caj_top - 110.0
    msp.add_lwpolyline(
        [(x_izq_etq, y_caj_top), (x_total, y_caj_top), (x_total, y_caj_bot), (x_izq_etq, y_caj_bot)],
        close=True,
        dxfattribs={"layer": "PERFIL_GUITARRA"},
    )
    x_caj_mid = x_total * 0.55
    msp.add_line((x_caj_mid, y_caj_top), (x_caj_mid, y_caj_bot), dxfattribs={"layer": "PERFIL_GUITARRA"})
    msp.add_text(
        f"PLANO: PERFIL LONGITUDINAL DE CONDUCCION DN {dn_mm} mm",
        height=24.0,
        dxfattribs={"layer": "PERFIL_TEXTOS"},
    ).set_placement((x_izq_etq + 40.0, y_caj_top - 35.0), align=TextEntityAlignment.MIDDLE_LEFT)
    msp.add_text(
        f"LONGITUD 2D: {long_2d:.2f} m  |  LONGITUD 3D: {long_3d:.2f} m",
        height=20.0,
        dxfattribs={"layer": "PERFIL_TEXTOS"},
    ).set_placement((x_izq_etq + 40.0, y_caj_top - 78.0), align=TextEntityAlignment.MIDDLE_LEFT)
    msp.add_text(
        f"ESCALA H=1:1000 | V=1:100 (Exageracion V: {exageracion_v:g}x)",
        height=22.0,
        dxfattribs={"layer": "PERFIL_TEXTOS"},
    ).set_placement(((x_caj_mid + x_total) * 0.5, (y_caj_top + y_caj_bot) * 0.5), align=TextEntityAlignment.MIDDLE_CENTER)

    ruta_dxf.parent.mkdir(parents=True, exist_ok=True)
    doc.saveas(ruta_dxf)


def generar_excel(
    ruta_xlsx: Path,
    resumen: Dict[str, object],
    vertices: Sequence[VerticeEje],
    estaciones: Sequence[EstacionPerfil],
    singulares: Sequence[PuntoSingular],
    conteo_codos: Counter,
) -> None:
    """Genera el libro Excel resumen_trazado_DN600.xlsx con 4 hojas formateadas."""
    wb = Workbook()

    font_titulo = Font(name="Arial", size=12, bold=True, color="000000")
    font_cab = Font(name="Arial", size=10, bold=True, color="000000")
    font_dato = Font(name="Arial", size=10, bold=False, color="000000")
    fill_cab = PatternFill(start_color="E6E6E6", end_color="E6E6E6", fill_type="solid")
    borde_fino = Side(border_style="thin", color="000000")
    borde = Border(left=borde_fino, right=borde_fino, top=borde_fino, bottom=borde_fino)

    def estilizar_tabla(ws, fila_cab: int, n_cols: int, n_filas_datos: int):
        for col in range(1, n_cols + 1):
            c = ws.cell(row=fila_cab, column=col)
            c.font = font_cab
            c.fill = fill_cab
            c.border = borde
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for row in range(fila_cab + 1, fila_cab + 1 + n_filas_datos):
            for col in range(1, n_cols + 1):
                c = ws.cell(row=row, column=col)
                c.font = font_dato
                c.border = borde
                c.alignment = Alignment(vertical="center")
        for col in range(1, n_cols + 1):
            max_len = 0
            for row in range(fila_cab, fila_cab + 1 + n_filas_datos):
                val = ws.cell(row=row, column=col).value
                max_len = max(max_len, len(str(val)) if val is not None else 0)
            ws.column_dimensions[get_column_letter(col)].width = min(max(max_len + 4, 12), 42)

    # Hoja 1: Resumen General
    ws1 = wb.active
    ws1.title = "Resumen General"
    ws1["A1"] = f"RESUMEN DE TRAZADO - TUBERÍA DN {resumen['dn_mm']} mm"
    ws1["A1"].font = font_titulo

    filas_resumen = [
        ("Archivo DXF origen", str(resumen["dxf_path"])),
        ("Capa del eje utilizada", str(resumen["capa_eje"])),
        ("Capas topográficas", "C-TOPO-MAJR (LWPOLYLINE) y Contour_Line_Minor (POLYLINE 3D)"),
        ("Diámetro nominal (DN)", f"{resumen['dn_mm']} mm ({resumen['diametro_m']:.3f} m)"),
        ("Recubrimiento mínimo exigido", f"{resumen['recubrimiento_min_m']:.2f} m"),
        ("Longitud comercial del tubo", f"{resumen['long_tubo_m']:.2f} m"),
        ("Longitud total en planta (2D)", f"{resumen['long_2d_m']:.2f} m"),
        ("Longitud total desarrollada tubería (3D)", f"{resumen['long_3d_m']:.2f} m"),
        ("Diferencia 3D - 2D", f"{resumen['long_3d_m'] - resumen['long_2d_m']:.2f} m"),
        ("Número estimado de tubos (exacto)", f"{resumen['tubos_exacto']:.2f} ud"),
        ("Número estimado de tubos (entero superior)", f"{resumen['tubos_enteros']} ud"),
        ("Cota terreno mínima / máxima", f"{resumen['z_terr_min']:.2f} m / {resumen['z_terr_max']:.2f} m"),
        ("Cota rasante mínima / máxima", f"{resumen['z_ras_min']:.2f} m / {resumen['z_ras_max']:.2f} m"),
        ("Profundidad excavación mín / máx / media", f"{resumen['prof_min']:.2f} m / {resumen['prof_max']:.2f} m / {resumen['prof_med']:.2f} m"),
        ("Recubrimiento mínimo alcanzado", f"{resumen['recub_min']:.2f} m"),
        ("Número de vértices del eje", str(len(vertices))),
        ("Número de puntos singulares identificados", str(len(singulares))),
    ]
    ws1.append([])
    ws1.append(["Parámetro", "Valor"])
    for k, v in filas_resumen:
        ws1.append([k, v])
    estilizar_tabla(ws1, 3, 2, len(filas_resumen))

    # Tabla de resumen de codos en hoja 1
    fila_codos_cab = 3 + len(filas_resumen) + 2
    ws1.cell(row=fila_codos_cab - 1, column=1, value="Estimación de codos en planta").font = font_titulo
    ws1.cell(row=fila_codos_cab, column=1, value="Tipo de codo / solución")
    ws1.cell(row=fila_codos_cab, column=2, value="Cantidad (ud)")
    codos_items = sorted(conteo_codos.items())
    for idx, (tipo_c, cant) in enumerate(codos_items, start=1):
        ws1.cell(row=fila_codos_cab + idx, column=1, value=tipo_c)
        ws1.cell(row=fila_codos_cab + idx, column=2, value=cant)
    estilizar_tabla(ws1, fila_codos_cab, 2, len(codos_items))
    ws1.column_dimensions["A"].width = 44
    ws1.column_dimensions["B"].width = 58

    # Hoja 2: Vértices y Codos
    ws2 = wb.create_sheet("Vértices y Codos")
    cabs2 = [
        "Vértice",
        "PK",
        "PK (m)",
        "X (m)",
        "Y (m)",
        "Cota Terreno (m)",
        "Cota Rasante (m)",
        "Prof. Excavación (m)",
        "Recubrimiento (m)",
        "Long. 2D tramo (m)",
        "Long. 3D tramo (m)",
        "Deflexión (°)",
        "Codo / Solución",
    ]
    ws2.append(cabs2)
    for v in vertices:
        ws2.append([
            v.indice,
            formatear_pk(v.pk),
            round(v.pk, 2),
            round(v.x, 3),
            round(v.y, 3),
            round(v.z_terreno, 2),
            round(v.z_rasante, 2),
            round(v.profundidad, 2),
            round(v.recubrimiento, 2),
            round(v.long_2d_tramo, 2),
            round(v.long_3d_tramo, 2),
            round(v.angulo_deflexion_deg, 2),
            v.tipo_codo,
        ])
    estilizar_tabla(ws2, 1, len(cabs2), len(vertices))

    # Hoja 3: Estaciones Perfil (cada 25 m)
    ws3 = wb.create_sheet("Perfil cada 25m")
    cabs3 = [
        "PK",
        "PK (m)",
        "X (m)",
        "Y (m)",
        "Cota Terreno (m)",
        "Cota Rasante (m)",
        "Cota Clave (m)",
        "Recubrimiento (m)",
        "Prof. Excavación (m)",
        "Pendiente (%)",
    ]
    ws3.append(cabs3)
    for est in estaciones:
        ws3.append([
            formatear_pk(est.pk),
            round(est.pk, 2),
            round(est.x, 3),
            round(est.y, 3),
            round(est.z_terreno, 2),
            round(est.z_rasante, 2),
            round(est.z_clave, 2),
            round(est.recubrimiento, 2),
            round(est.profundidad, 2),
            round(est.pendiente_pct, 2),
        ])
    estilizar_tabla(ws3, 1, len(cabs3), len(estaciones))

    # Hoja 4: Puntos Singulares
    ws4 = wb.create_sheet("Puntos Singulares")
    cabs4 = ["PK", "PK (m)", "X (m)", "Y (m)", "Cota Terreno (m)", "Cota Rasante (m)", "Tipo", "Detalle"]
    ws4.append(cabs4)
    for ps in singulares:
        ws4.append([
            formatear_pk(ps.pk),
            round(ps.pk, 2),
            round(ps.x, 3),
            round(ps.y, 3),
            round(ps.z_terreno, 2),
            round(ps.z_rasante, 2),
            ps.tipo,
            ps.detalle,
        ])
    estilizar_tabla(ws4, 1, len(cabs4), len(singulares))

    ruta_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(ruta_xlsx)


def aplicar_estilo_celda_docx(celda, texto: str, negrita: bool = False, fondo: Optional[str] = None, alineacion=WD_ALIGN_PARAGRAPH.LEFT):
    """Aplica formato Arial 11 pt negro #000000 y bordes finos a una celda de Word."""
    celda.text = ""
    celda.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p = celda.paragraphs[0]
    p.alignment = alineacion
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run(texto)
    run.font.name = "Arial"
    run.font.size = Pt(11)
    run.font.bold = negrita
    run.font.color.rgb = COLOR_NEGRO

    tcPr = celda._tc.get_or_add_tcPr()
    if fondo:
        shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fondo}"/>')
        tcPr.append(shading)

    tcBorders = OxmlElement("w:tcBorders")
    for lado in ("top", "left", "bottom", "right"):
        b = OxmlElement(f"w:{lado}")
        b.set(qn("w:val"), "single")
        b.set(qn("w:sz"), "4")
        b.set(qn("w:space"), "0")
        b.set(qn("w:color"), COLOR_BORDE)
        tcBorders.append(b)
    tcPr.append(tcBorders)


def agregar_parrafo_docx(doc: Document, texto: str, negrita: bool = False, size_pt: int = 11, space_after: int = 6):
    """Añade un párrafo en Arial negro #000000."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    run = p.add_run(texto)
    run.font.name = "Arial"
    run.font.size = Pt(size_pt)
    run.font.bold = negrita
    run.font.color.rgb = COLOR_NEGRO
    return p


def _extraer_prominencia(detalle: str) -> float:
    """Extrae el valor numérico de prominencia desde el texto de detalle."""
    for token in detalle.replace(",", ".").split():
        try:
            return float(token)
        except ValueError:
            continue
    return 0.0


def generar_docx(
    ruta_docx: Path,
    ruta_png: Path,
    resumen: Dict[str, object],
    vertices: Sequence[VerticeEje],
    singulares: Sequence[PuntoSingular],
    conteo_codos: Counter,
    estaciones: Sequence[EstacionPerfil] = (),
) -> None:
    """Genera el anejo en Word (.docx) con tipografía Arial 11 pt negro #000000."""
    doc = Document()

    # Configurar estilo Normal en Arial 11 pt negro #000000
    estilo_normal = doc.styles["Normal"]
    estilo_normal.font.name = "Arial"
    estilo_normal.font.size = Pt(11)
    estilo_normal.font.color.rgb = COLOR_NEGRO

    for sec in doc.sections:
        sec.top_margin = Cm(2.0)
        sec.bottom_margin = Cm(2.0)
        sec.left_margin = Cm(2.0)
        sec.right_margin = Cm(2.0)

    # Título
    p_tit = agregar_parrafo_docx(
        doc,
        f"ANEJO DE TRAZADO Y PERFIL LONGITUDINAL - CONDUCCIÓN DN {resumen['dn_mm']} mm",
        negrita=True,
        size_pt=11,
        space_after=10,
    )
    p_tit.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # 1. Objeto
    agregar_parrafo_docx(doc, "1. OBJETO Y ALCANCE", negrita=True, space_after=4)
    agregar_parrafo_docx(
        doc,
        f"El presente anejo recoge la definición geométrica en planta y alzado del trazado de la "
        f"conducción de diámetro nominal DN {resumen['dn_mm']} mm obtenida directamente a partir "
        f"del archivo CAD/DXF de proyecto, incluyendo el cálculo de longitudes 2D y 3D, la "
        f"estimación de tubería comercial de {resumen['long_tubo_m']:.2f} m, codos en planta, puntos "
        f"singulares y el perfil longitudinal con guitarra de datos.",
        space_after=8,
    )

    # 2. Datos de partida
    agregar_parrafo_docx(doc, "2. DATOS DE PARTIDA Y CRITERIOS DE DISEÑO", negrita=True, space_after=4)
    agregar_parrafo_docx(
        doc,
        f"• Archivo DXF origen: {resumen['dxf_path']}\n"
        f"• Capa del eje procesada: {resumen['capa_eje']} ({len(vertices)} vértices en planta)\n"
        f"• Capas topográficas leídas: C-TOPO-MAJR (LWPOLYLINE, propiedad elevation) y "
        f"Contour_Line_Minor (POLYLINE 3D, coordenada Z de vértices), filtrando cualquier "
        f"entidad o vértice con cota Z <= 0.\n"
        f"• Diámetro nominal: DN {resumen['dn_mm']} mm ({resumen['diametro_m']:.3f} m).\n"
        f"• Recubrimiento mínimo sobre clave de tubería: {resumen['recubrimiento_min_m']:.2f} m.\n"
        f"• Longitud comercial de tubo: {resumen['long_tubo_m']:.2f} m.",
        space_after=8,
    )

    # 3. Resumen geométrico
    agregar_parrafo_docx(doc, "3. RESUMEN GEOMÉTRICO DEL TRAZADO", negrita=True, space_after=4)
    datos_tabla = [
        ("Longitud total en planta (2D)", f"{resumen['long_2d_m']:.2f} m"),
        ("Longitud total desarrollada tubería (3D)", f"{resumen['long_3d_m']:.2f} m"),
        ("Cota terreno (mín. / máx.)", f"{resumen['z_terr_min']:.2f} m / {resumen['z_terr_max']:.2f} m"),
        ("Cota rasante solera (mín. / máx.)", f"{resumen['z_ras_min']:.2f} m / {resumen['z_ras_max']:.2f} m"),
        (
            "Profundidad de excavación (mín. / máx. / media)",
            f"{resumen['prof_min']:.2f} m / {resumen['prof_max']:.2f} m / {resumen['prof_med']:.2f} m",
        ),
        ("Recubrimiento mínimo verificado", f"{resumen['recub_min']:.2f} m"),
        (
            f"Tubos comerciales de {resumen['long_tubo_m']:.2f} m",
            f"{resumen['tubos_enteros']} ud (exacto: {resumen['tubos_exacto']:.2f} ud)",
        ),
    ]
    t1 = doc.add_table(rows=len(datos_tabla) + 1, cols=2)
    t1.alignment = WD_TABLE_ALIGNMENT.CENTER
    aplicar_estilo_celda_docx(t1.cell(0, 0), "Parámetro", negrita=True, fondo=COLOR_FONDO_CABECERA)
    aplicar_estilo_celda_docx(t1.cell(0, 1), "Valor", negrita=True, fondo=COLOR_FONDO_CABECERA)
    for i, (k, v) in enumerate(datos_tabla, start=1):
        aplicar_estilo_celda_docx(t1.cell(i, 0), k)
        aplicar_estilo_celda_docx(t1.cell(i, 1), v)

    agregar_parrafo_docx(doc, "", space_after=6)

    # 4. Estimación de codos y puntos singulares
    agregar_parrafo_docx(doc, "4. ESTIMACIÓN DE CODOS Y PUNTOS SINGULARES", negrita=True, space_after=4)
    codos_ord = sorted(conteo_codos.items())
    t2 = doc.add_table(rows=len(codos_ord) + 1, cols=2)
    t2.alignment = WD_TABLE_ALIGNMENT.CENTER
    aplicar_estilo_celda_docx(t2.cell(0, 0), "Tipo de codo / solución en vértices", negrita=True, fondo=COLOR_FONDO_CABECERA)
    aplicar_estilo_celda_docx(t2.cell(0, 1), "Cantidad (ud)", negrita=True, fondo=COLOR_FONDO_CABECERA, alineacion=WD_ALIGN_PARAGRAPH.RIGHT)
    for i, (tipo_c, cant) in enumerate(codos_ord, start=1):
        aplicar_estilo_celda_docx(t2.cell(i, 0), tipo_c)
        aplicar_estilo_celda_docx(t2.cell(i, 1), str(cant), alineacion=WD_ALIGN_PARAGRAPH.RIGHT)

    agregar_parrafo_docx(doc, "", space_after=6)
    agregar_parrafo_docx(
        doc,
        f"Se han identificado {len(singulares)} puntos singulares (vértices con codo >= 2°, "
        f"puntos altos para ventosa y puntos bajos para desagüe con prominencia >= "
        f"{resumen['prominencia_min_m']:.2f} m y separación >= {resumen['separacion_min_m']:.1f} m). "
        f"El detalle completo figura en el libro Excel adjunto (hoja 'Puntos Singulares').",
        space_after=8,
    )

    # 5. Perfil longitudinal
    agregar_parrafo_docx(doc, "5. PERFIL LONGITUDINAL", negrita=True, space_after=4)
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.add_run().add_picture(str(ruta_png), width=Cm(17.0))
    p_pie = agregar_parrafo_docx(
        doc,
        f"Figura 1. Perfil longitudinal de la conducción DN {resumen['dn_mm']} mm y guitarra de datos.",
        space_after=8,
    )
    p_pie.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # 6. Tabla resumen de puntos singulares principales (máx 25 filas principales o todos si <= 30)
    agregar_parrafo_docx(doc, "6. RELACIÓN DE PUNTOS SINGULARES PRINCIPALES", negrita=True, space_after=4)
    muestra_sing = [
        s
        for s in singulares
        if s.tipo != "Vértice en planta"
        or "Codo 22°30'" in s.detalle
        or "Codo 45°" in s.detalle
        or "Codo 90°" in s.detalle
        or "Pieza especial" in s.detalle
    ][:25]
    if not muestra_sing:
        muestra_sing = list(singulares)[:20]
    if len(muestra_sing) < len(singulares):
        agregar_parrafo_docx(
            doc,
            f"Nota: La siguiente tabla muestra un extracto de {len(muestra_sing)} puntos singulares "
            f"principales de un total de {len(singulares)} identificados (vértices con codos >= 22°30', "
            f"ventosas y desagües). La relación completa se recoge en la hoja 'Puntos Singulares' "
            f"del archivo Excel.",
            space_after=4,
        )
    t3 = doc.add_table(rows=len(muestra_sing) + 1, cols=5)
    t3.alignment = WD_TABLE_ALIGNMENT.CENTER
    cabs = ["PK", "Cota Terr. (m)", "Cota Ras. (m)", "Tipo", "Detalle"]
    for c_idx, c_txt in enumerate(cabs):
        aplicar_estilo_celda_docx(t3.cell(0, c_idx), c_txt, negrita=True, fondo=COLOR_FONDO_CABECERA)
    for r_idx, ps in enumerate(muestra_sing, start=1):
        aplicar_estilo_celda_docx(t3.cell(r_idx, 0), formatear_pk(ps.pk))
        aplicar_estilo_celda_docx(t3.cell(r_idx, 1), f"{ps.z_terreno:.2f}", alineacion=WD_ALIGN_PARAGRAPH.RIGHT)
        aplicar_estilo_celda_docx(t3.cell(r_idx, 2), f"{ps.z_rasante:.2f}", alineacion=WD_ALIGN_PARAGRAPH.RIGHT)
        aplicar_estilo_celda_docx(t3.cell(r_idx, 3), ps.tipo)
        aplicar_estilo_celda_docx(t3.cell(r_idx, 4), ps.detalle)

    agregar_parrafo_docx(doc, "", space_after=6)

    # 7. Observaciones técnicas sobre pendientes y aparatos de purga y vaciado
    agregar_parrafo_docx(
        doc,
        "7. OBSERVACIONES TÉCNICAS SOBRE PENDIENTES Y APARATOS DE PURGA Y VACIADO",
        negrita=True,
        space_after=4,
    )

    est_con_pend = list(estaciones[1:]) if len(estaciones) > 1 else list(estaciones)
    est_pend12 = [e for e in est_con_pend if abs(e.pendiente_pct) >= 12.0]
    est_pend15 = [e for e in est_con_pend if abs(e.pendiente_pct) >= 15.0]
    if est_con_pend:
        e_max_pos = max(est_con_pend, key=lambda e: e.pendiente_pct)
        e_max_neg = min(est_con_pend, key=lambda e: e.pendiente_pct)
        max_pos_txt = f"+{e_max_pos.pendiente_pct:.2f} % (PK {formatear_pk(e_max_pos.pk)})"
        max_neg_txt = f"{e_max_neg.pendiente_pct:.2f} % (PK {formatear_pk(e_max_neg.pk)})"
        max_salto = 0.0
        pk_salto = 0.0
        for idx_s in range(1, len(est_con_pend)):
            salto = abs(est_con_pend[idx_s].pendiente_pct - est_con_pend[idx_s - 1].pendiente_pct)
            if salto > max_salto:
                max_salto = salto
                pk_salto = est_con_pend[idx_s].pk
        salto_txt = (
            f" Asimismo, el mayor cambio brusco de pendiente entre estaciones consecutivas alcanza "
            f"{max_salto:.2f} puntos porcentuales en el entorno del PK {formatear_pk(pk_salto)}."
            if max_salto >= 10.0
            else ""
        )
    else:
        max_pos_txt = "N/D"
        max_neg_txt = "N/D"
        salto_txt = ""

    texto_pend = (
        f"• Tramos de pendiente pronunciada: sobre las {len(est_con_pend)} estaciones del muestreo cada 25 m, "
        f"se registran {len(est_pend12)} puntos con pendiente |i| >= 12 % (de los cuales {len(est_pend15)} "
        f"alcanzan o superan el 15 %). La pendiente máxima positiva es de {max_pos_txt} y la máxima negativa "
        f"de {max_neg_txt}.{salto_txt} En los subtramos con pendiente >= 15 % se recomienda valorar la ejecución "
        f"de trabas o macizos de anclaje de hormigón, el empleo de uniones acerrojadas (según el material "
        f"definitivo de la tubería) y medidas de control de escorrentía en zanja."
    )
    agregar_parrafo_docx(doc, texto_pend, space_after=6)

    ventosas = sorted(
        [s for s in singulares if s.tipo == "Punto alto (Ventosa)"],
        key=lambda s: _extraer_prominencia(s.detalle),
        reverse=True,
    )
    desagues = sorted(
        [s for s in singulares if s.tipo == "Punto bajo (Desagüe)"],
        key=lambda s: _extraer_prominencia(s.detalle),
        reverse=True,
    )

    def _resumir_top(lista: Sequence[PuntoSingular], n: int = 2) -> str:
        if not lista:
            return "ninguno"
        partes = []
        for s in lista[:n]:
            prom = _extraer_prominencia(s.detalle)
            partes.append(f"PK {formatear_pk(s.pk)} (cota terreno {s.z_terreno:.2f} m, prominencia {prom:.2f} m)")
        return "; ".join(partes)

    long_total_2d = float(resumen["long_2d_m"])
    vent_extremos = [s for s in ventosas if s.pk < 50.0 or (long_total_2d - s.pk) < 50.0]
    nota_extremos = (
        f" En particular, las ventosas próximas a los extremos del trazado "
        f"({', '.join('PK ' + formatear_pk(s.pk) for s in vent_extremos)}, a menos de 50 m del inicio o final) "
        if vent_extremos
        else " Las ventosas próximas a los extremos del trazado (a menos de 50 m del inicio o del final) "
    )

    texto_aparatos = (
        f"• Aparatos de purga (ventosas) y vaciado (desagües): tras el filtrado por prominencia y separación "
        f"mínima, se disponen {len(ventosas)} puntos altos (ventosa) y {len(desagues)} puntos bajos (desagüe). "
        f"Destacan por su mayor prominencia en ventosas: {_resumir_top(ventosas)}; y en desagües: "
        f"{_resumir_top(desagues)}.{nota_extremos}deberán coordinarse con las arquetas de conexión o nudos "
        f"previstos durante el replanteo en obra."
    )
    agregar_parrafo_docx(doc, texto_aparatos, space_after=8)

    ruta_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(ruta_docx)


def detectar_extremos_rasante_filtrados(
    pks_finos: np.ndarray,
    z_ras_fino: np.ndarray,
    z_terr_fino: np.ndarray,
    pks_vertices: np.ndarray,
    axis_pts: np.ndarray,
    prominencia_min_m: float = 1.50,
    separacion_min_m: float = 100.0,
) -> Tuple[List[PuntoSingular], Dict[str, int]]:
    """Detecta puntos altos (ventosas) y bajos (desagües) representativos filtrando
    micro-ondulaciones por prominencia mínima y separación mínima en planta."""
    # Conteo bruto antes del filtro (cambios de signo de pendiente entre muestras consecutivas)
    ventosas_bruto = 0
    desagues_bruto = 0
    for k in range(1, len(pks_finos) - 1):
        p_ant = (z_ras_fino[k] - z_ras_fino[k - 1]) / max(1e-6, pks_finos[k] - pks_finos[k - 1])
        p_sig = (z_ras_fino[k + 1] - z_ras_fino[k]) / max(1e-6, pks_finos[k + 1] - pks_finos[k])
        if p_ant > 0.001 and p_sig < -0.001:
            ventosas_bruto += 1
        elif p_ant < -0.001 and p_sig > 0.001:
            desagues_bruto += 1

    # Detección por prominencia topográfica con scipy.signal.find_peaks
    idx_altos, props_altos = find_peaks(z_ras_fino, prominence=prominencia_min_m)
    idx_bajos, props_bajos = find_peaks(-z_ras_fino, prominence=prominencia_min_m)

    candidatos: List[Tuple[float, int, str, float]] = []
    for idx, prom in zip(idx_altos, props_altos["prominences"]):
        candidatos.append((float(prom), int(idx), "Punto alto (Ventosa)", float(prom)))
    for idx, prom in zip(idx_bajos, props_bajos["prominences"]):
        candidatos.append((float(prom), int(idx), "Punto bajo (Desagüe)", float(prom)))

    # Ordenar por prominencia descendente y aplicar separación mínima en planta
    candidatos.sort(key=lambda item: item[0], reverse=True)
    seleccionados: List[Tuple[int, str, float]] = []
    pks_sel: List[float] = []
    for _, idx, tipo, prom in candidatos:
        pk_cand = float(pks_finos[idx])
        if any(abs(pk_cand - pk_prev) < separacion_min_m for pk_prev in pks_sel):
            continue
        seleccionados.append((idx, tipo, prom))
        pks_sel.append(pk_cand)

    resultados: List[PuntoSingular] = []
    ventosas_filt = 0
    desagues_filt = 0
    for idx, tipo, prom in seleccionados:
        pk_k = float(pks_finos[idx])
        xk = float(np.interp(pk_k, pks_vertices, axis_pts[:, 0]))
        yk = float(np.interp(pk_k, pks_vertices, axis_pts[:, 1]))
        ztk = float(z_terr_fino[idx])
        zrk = float(z_ras_fino[idx])
        if tipo == "Punto alto (Ventosa)":
            ventosas_filt += 1
        else:
            desagues_filt += 1
        resultados.append(
            PuntoSingular(
                pk=pk_k,
                x=xk,
                y=yk,
                z_terreno=ztk,
                z_rasante=zrk,
                tipo=tipo,
                detalle=f"Prominencia {prom:.2f} m",
            )
        )

    conteos = {
        "ventosas_bruto": ventosas_bruto,
        "desagues_bruto": desagues_bruto,
        "ventosas_filtrado": ventosas_filt,
        "desagues_filtrado": desagues_filt,
    }
    return resultados, conteos


def ejecutar_pipeline(
    dxf_path: Path,
    capa_eje: str,
    capa_topo_mayor: str,
    capa_topo_menor: str,
    inicio_x: Optional[float],
    inicio_y: Optional[float],
    dn_mm: int,
    recubrimiento_min_m: float,
    long_tubo_m: float,
    dir_salidas: Path,
    prominencia_min_m: float = 1.50,
    separacion_min_m: float = 100.0,
    solo_dxf: bool = False,
    solo_docx: bool = False,
) -> None:
    print(f"Leyendo DXF: {dxf_path}")
    doc_dxf = ezdxf.readfile(str(dxf_path))
    msp = doc_dxf.modelspace()

    inicio_xy = (inicio_x, inicio_y) if (inicio_x is not None and inicio_y is not None) else None
    axis_pts, capa_eje_usada = extraer_eje_dxf(msp, capa_eje, inicio_xy=inicio_xy)
    print(f"Eje extraido de capa '{capa_eje_usada}': {len(axis_pts)} vertices")

    topo_xyz, topo_stats = extraer_topografia_dxf(msp, capa_topo_mayor, capa_topo_menor)
    print(
        f"Topografia valida (Z > 0): {len(topo_xyz)} puntos "
        f"(ignorados <=0: MAJR={topo_stats['entidades_mayor_ignoradas']}, "
        f"MINOR={topo_stats['vertices_menor_ignorados']})"
    )

    topo_corredor = filtrar_corredor_topografia(topo_xyz, axis_pts, ancho_corredor_m=80.0)
    print(f"Puntos topograficos en corredor (<=80 m): {len(topo_corredor)}")

    # PK acumulados en los vértices del eje
    diffs = np.diff(axis_pts, axis=0)
    seg_lens = np.hypot(diffs[:, 0], diffs[:, 1])
    pks_vertices = np.concatenate([[0.0], np.cumsum(seg_lens)])
    long_2d_total = float(pks_vertices[-1])

    # Malla fina cada 10 m (+ vértices) para interpolar terreno linealmente y trazar rasante paralela
    pks_reg = np.arange(0.0, long_2d_total, 10.0)
    pks_finos = np.unique(np.concatenate([pks_reg, pks_vertices, [long_2d_total]]))
    x_fino = np.interp(pks_finos, pks_vertices, axis_pts[:, 0])
    y_fino = np.interp(pks_finos, pks_vertices, axis_pts[:, 1])
    z_terr_fino = interpolar_cota_terreno(np.column_stack([x_fino, y_fino]), topo_corredor)

    diametro_m = dn_mm / 1000.0
    pk_nodos_ras, z_nodos_ras, z_ras_fino = calcular_rasante_paralela(
        pks_finos, z_terr_fino, diametro_m, recubrimiento_min_m
    )

    # Longitud 3D real de la tubería sobre la rasante
    dz_fino = np.diff(z_ras_fino)
    dx_fino = np.diff(pks_finos)
    long_3d_total = float(np.sum(np.hypot(dx_fino, dz_fino)))

    # Vértices del eje con sus parámetros
    vertices: List[VerticeEje] = []
    conteo_codos: Counter = Counter()
    singulares: List[PuntoSingular] = []

    for i in range(len(axis_pts)):
        pk_v = float(pks_vertices[i])
        zt = float(np.interp(pk_v, pks_finos, z_terr_fino))
        zr = float(np.interp(pk_v, pks_finos, z_ras_fino))
        prof = zt - zr
        recub = prof - diametro_m

        if i == 0:
            l2d = 0.0
            l3d = 0.0
        else:
            l2d = float(seg_lens[i - 1])
            zr_prev = float(np.interp(pks_vertices[i - 1], pks_finos, z_ras_fino))
            l3d = math.hypot(l2d, zr - zr_prev)

        if 0 < i < len(axis_pts) - 1:
            v1 = axis_pts[i] - axis_pts[i - 1]
            v2 = axis_pts[i + 1] - axis_pts[i]
            n1 = float(np.linalg.norm(v1))
            n2 = float(np.linalg.norm(v2))
            if n1 > 1e-6 and n2 > 1e-6:
                cos_a = float(np.clip(np.dot(v1, v2) / (n1 * n2), -1.0, 1.0))
                ang_deg = math.degrees(math.acos(cos_a))
            else:
                ang_deg = 0.0
            tipo_c = clasificar_codo_comercial(ang_deg)
            conteo_codos[tipo_c] += 1
            if ang_deg >= 2.0:
                singulares.append(
                    PuntoSingular(
                        pk=pk_v,
                        x=float(axis_pts[i, 0]),
                        y=float(axis_pts[i, 1]),
                        z_terreno=zt,
                        z_rasante=zr,
                        tipo="Vértice en planta",
                        detalle=f"Deflexión {ang_deg:.2f}° -> {tipo_c}",
                    )
                )
        else:
            ang_deg = 0.0
            tipo_c = "Extremo del trazado"

        vertices.append(
            VerticeEje(
                indice=i + 1,
                pk=pk_v,
                x=float(axis_pts[i, 0]),
                y=float(axis_pts[i, 1]),
                z_terreno=zt,
                z_rasante=zr,
                profundidad=prof,
                recubrimiento=recub,
                long_2d_tramo=l2d,
                long_3d_tramo=l3d,
                angulo_deflexion_deg=ang_deg,
                tipo_codo=tipo_c,
            )
        )

    # Puntos altos (ventosas) y bajos (desagües) filtrados por prominencia y separación
    extremos_sing, conteos_ext = detectar_extremos_rasante_filtrados(
        pks_finos=pks_finos,
        z_ras_fino=z_ras_fino,
        z_terr_fino=z_terr_fino,
        pks_vertices=pks_vertices,
        axis_pts=axis_pts,
        prominencia_min_m=prominencia_min_m,
        separacion_min_m=separacion_min_m,
    )
    singulares.extend(extremos_sing)
    print(
        f"Ventosas: {conteos_ext['ventosas_bruto']} (antes) -> {conteos_ext['ventosas_filtrado']} (despues) | "
        f"Desagues: {conteos_ext['desagues_bruto']} (antes) -> {conteos_ext['desagues_filtrado']} (despues)"
    )

    singulares.sort(key=lambda s: s.pk)

    # Estaciones cada 25 m
    pks_est = list(np.arange(0.0, long_2d_total, 25.0))
    if abs(pks_est[-1] - long_2d_total) > 0.5:
        pks_est.append(long_2d_total)
    estaciones: List[EstacionPerfil] = []
    for idx_e, pk_e in enumerate(pks_est):
        xe = float(np.interp(pk_e, pks_vertices, axis_pts[:, 0]))
        ye = float(np.interp(pk_e, pks_vertices, axis_pts[:, 1]))
        zt = float(np.interp(pk_e, pks_finos, z_terr_fino))
        zr = float(np.interp(pk_e, pks_finos, z_ras_fino))
        if idx_e == 0:
            pend = 0.0
        else:
            pk_prev = pks_est[idx_e - 1]
            zr_prev = float(np.interp(pk_prev, pks_finos, z_ras_fino))
            pend = 100.0 * (zr - zr_prev) / max(1e-6, pk_e - pk_prev)
        estaciones.append(
            EstacionPerfil(
                pk=float(pk_e),
                x=xe,
                y=ye,
                z_terreno=zt,
                z_rasante=zr,
                z_clave=zr + diametro_m,
                recubrimiento=zt - (zr + diametro_m),
                profundidad=zt - zr,
                pendiente_pct=pend,
            )
        )

    prof_arr = z_terr_fino - z_ras_fino
    recub_arr = prof_arr - diametro_m
    tubos_exacto = long_3d_total / long_tubo_m
    tubos_enteros = int(math.ceil(tubos_exacto))

    resumen: Dict[str, object] = {
        "dxf_path": dxf_path,
        "capa_eje": capa_eje_usada,
        "dn_mm": dn_mm,
        "diametro_m": diametro_m,
        "recubrimiento_min_m": recubrimiento_min_m,
        "long_tubo_m": long_tubo_m,
        "long_2d_m": long_2d_total,
        "long_3d_m": long_3d_total,
        "tubos_exacto": tubos_exacto,
        "tubos_enteros": tubos_enteros,
        "z_terr_min": float(np.min(z_terr_fino)),
        "z_terr_max": float(np.max(z_terr_fino)),
        "z_ras_min": float(np.min(z_ras_fino)),
        "z_ras_max": float(np.max(z_ras_fino)),
        "prof_min": float(np.min(prof_arr)),
        "prof_max": float(np.max(prof_arr)),
        "prof_med": float(np.mean(prof_arr)),
        "recub_min": float(np.min(recub_arr)),
        "prominencia_min_m": prominencia_min_m,
        "separacion_min_m": separacion_min_m,
    }

    os.makedirs(dir_salidas, exist_ok=True)
    ruta_png = dir_salidas / f"perfil_longitudinal_DN{dn_mm}.png"
    ruta_dxf_perfil = dir_salidas / f"perfil_longitudinal_DN{dn_mm}.dxf"
    ruta_xlsx = dir_salidas / f"resumen_trazado_DN{dn_mm}.xlsx"
    ruta_docx = dir_salidas / f"anejo_trazado_DN{dn_mm}.docx"

    if not solo_dxf and not solo_docx:
        generar_perfil_png(
            ruta_png, pks_finos, z_terr_fino, z_ras_fino, diametro_m, dn_mm, long_2d_total, long_3d_total
        )
    if not solo_docx:
        generar_perfil_dxf(
            ruta_dxf_perfil,
            pks_finos,
            z_terr_fino,
            z_ras_fino,
            singulares,
            diametro_m,
            dn_mm,
            long_2d_total,
            long_3d_total,
        )
    if not solo_dxf and not solo_docx:
        generar_excel(ruta_xlsx, resumen, vertices, estaciones, singulares, conteo_codos)
    if not solo_dxf:
        generar_docx(ruta_docx, ruta_png, resumen, vertices, singulares, conteo_codos, estaciones)

    if not solo_dxf and not solo_docx:
        print(f"Generado: {ruta_png}")
    if not solo_docx:
        print(f"Generado: {ruta_dxf_perfil}")
    if not solo_dxf and not solo_docx:
        print(f"Generado: {ruta_xlsx}")
    if not solo_dxf:
        print(f"Generado: {ruta_docx}")


def main() -> None:
    parser = argparse.ArgumentParser(description="Genera anejo de trazado de tubería desde DXF.")
    parser.add_argument("--dxf", required=True, type=Path, help="Ruta al archivo DXF.")
    parser.add_argument("--capa-eje", default="C-ROAD", help="Capa del eje de la tubería.")
    parser.add_argument("--capa-topo-mayor", default="C-TOPO-MAJR", help="Capa de curvas maestras 2D.")
    parser.add_argument("--capa-topo-menor", default="Contour_Line_Minor", help="Capa de curvas 3D.")
    parser.add_argument("--inicio-x", type=float, default=None, help="Coordenada X aproximada PK 0+000.")
    parser.add_argument("--inicio-y", type=float, default=None, help="Coordenada Y aproximada PK 0+000.")
    parser.add_argument("--dn", type=int, default=600, help="Diámetro nominal en mm (por defecto 600).")
    parser.add_argument("--recubrimiento", type=float, default=1.0, help="Recubrimiento mínimo en m.")
    parser.add_argument("--long-tubo", type=float, default=6.0, help="Longitud comercial del tubo en m.")
    parser.add_argument("--prominencia-min", type=float, default=1.50, help="Prominencia mínima en m para ventosas y desagües.")
    parser.add_argument("--separacion-min", type=float, default=100.0, help="Separación mínima en m entre ventosas/desagües.")
    parser.add_argument("--salidas", type=Path, default=Path("salidas") / "perfil longitudinal", help="Carpeta de salida.")
    parser.add_argument("--solo-dxf", action="store_true", help="Regenera únicamente el DXF del perfil longitudinal.")
    parser.add_argument("--solo-docx", action="store_true", help="Regenera únicamente el documento Word.")

    args = parser.parse_args()
    ejecutar_pipeline(
        dxf_path=args.dxf,
        capa_eje=args.capa_eje,
        capa_topo_mayor=args.capa_topo_mayor,
        capa_topo_menor=args.capa_topo_menor,
        inicio_x=args.inicio_x,
        inicio_y=args.inicio_y,
        dn_mm=args.dn,
        recubrimiento_min_m=args.recubrimiento,
        long_tubo_m=args.long_tubo,
        dir_salidas=args.salidas,
        prominencia_min_m=args.prominencia_min,
        separacion_min_m=args.separacion_min,
        solo_dxf=args.solo_dxf,
        solo_docx=args.solo_docx,
    )


if __name__ == "__main__":
    main()
