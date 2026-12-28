#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Análisis hidrológico e hidráulico (Norma 5.2-IC) desde Excel y DXF.

Lee dinámicamente todos los parámetros desde:
  - entrada/parametros_drenaje_5_2_IC.xlsx (hoja 'Parametros_5_2_IC', col A clave, col C valor)
  - Archivo DXF indicado en el Excel (o sobreescrito por --dxf)

Genera en salidas/Calculo de drenaje, escurrentia sobre carretera y ODTs/:
  - estudio_drenaje_DN.xlsx (hoja 'Resultados_Cuencas' con resumen de cuencas, cunetas y ODTs)
  - cuencas_y_cruces_5_2_IC.dxf (eje, líneas de escorrentía, cuencas y puntos de cruce)
"""

from __future__ import annotations

import argparse
import math
import os
import shutil
from collections import deque
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Tuple

import ezdxf
import numpy as np
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from scipy.interpolate import LinearNDInterpolator, NearestNDInterpolator
from scipy.spatial import cKDTree


EXCEL_DEFECTO = Path("entrada") / "parametros_drenaje_5_2_IC.xlsx"
HOJA_PARAMETROS = "Parametros_5_2_IC"
HOJA_RESULTADOS = "Resultados_Cuencas"
CARPETA_SALIDAS_DEFECTO = (
    Path("salidas") / "Calculo de drenaje, escurrentia sobre carretera y ODTs"
)

DIAMETROS_COMERCIALES_MM = (600, 800, 1000, 1200, 1500, 1800, 2000)
MARCOS_COMERCIALES_M = ((2.0, 1.5), (2.5, 2.0), (3.0, 2.0), (3.5, 2.5), (4.0, 2.5), (5.0, 3.0))


@dataclass
class CuencaResultado:
    id_cuenca: str
    pk_cruce: float
    x_cruce: float
    y_cruce: float
    area_ha: float
    long_cauce_m: float
    pendiente_pct: float
    tc_h: float
    q_t25: float
    q_t100: float
    q_t500: Optional[float]
    tipo_obra: str
    seccion_propuesta: str
    observaciones: str
    poligono_xy: List[Tuple[float, float]]
    cauce_xy: List[Tuple[float, float]]


def formatear_pk(pk_m: float) -> str:
    km = int(pk_m // 1000)
    m = pk_m - km * 1000.0
    return f"{km}+{m:06.2f}"


def leer_parametros_excel(
    ruta_excel: Path,
) -> Tuple[Dict[str, object], Dict[str, str]]:
    """Lee columna A (clave) y columna C (valor) de Parametros_5_2_IC,
    registrando también la celda exacta (ej. 'C12') de cada clave."""
    wb = load_workbook(str(ruta_excel), data_only=True)
    if HOJA_PARAMETROS not in wb.sheetnames:
        raise ValueError(f"El libro '{ruta_excel}' no contiene la hoja '{HOJA_PARAMETROS}'.")
    ws = wb[HOJA_PARAMETROS]

    params: Dict[str, object] = {}
    celdas: Dict[str, str] = {}
    for row_idx, row in enumerate(ws.iter_rows(min_col=1, max_col=3, values_only=True), start=1):
        clave = row[0]
        valor = row[2]
        if clave is None:
            continue
        k = str(clave).strip()
        if not k or k.startswith(("1.", "2.", "3.", "4.", "5.")) or k in (
            "Clave Script",
            "PARÁMETROS HIDROLÓGICOS DE PARTIDA — NORMA 5.2-IC (DRENAJE SUPERFICIAL)",
        ):
            continue
        if isinstance(valor, str):
            valor = valor.strip()
            if valor == "":
                valor = None
        params[k] = valor
        celdas[k] = f"C{row_idx}"
    return params, celdas


def validar_parametros(
    params: Dict[str, object],
    celdas: Dict[str, str],
    dxf_override: Optional[Path] = None,
) -> Tuple[bool, List[str]]:
    """Comprueba que todos los parámetros obligatorios están informados."""
    faltantes: List[str] = []

    if dxf_override is None:
        val_dxf = params.get("archivo_dxf")
        if val_dxf is None:
            celda = celdas.get("archivo_dxf", "C?")
            faltantes.append(f"archivo_dxf (celda {celda})")

    obligatorios = ["capa_eje", "capas_topo", "Pd_T25", "Pd_T100", "I1_Id"]
    for k in obligatorios:
        if params.get(k) is None:
            celda = celdas.get(k, "C?")
            faltantes.append(f"{k} (celda {celda})")

    metodo = str(params.get("metodo_escorrentia") or "P0").lower()
    if "manual" in metodo or "c_" in metodo:
        if params.get("C_manual") is None and params.get("P0") is None:
            celda = celdas.get("C_manual", "C?")
            faltantes.append(f"C_manual (celda {celda})")
    else:
        if params.get("P0") is None and params.get("C_manual") is None:
            celda = celdas.get("P0", "C?")
            faltantes.append(f"P0 (celda {celda})")

    return len(faltantes) == 0, faltantes


def extraer_eje_dxf(msp, capa_eje: str) -> np.ndarray:
    """Extrae la polilínea del eje desde la capa indicada."""
    tramos: List[List[Tuple[float, float]]] = []
    for e in msp:
        if e.dxf.layer != capa_eje:
            continue
        t = e.dxftype()
        if t == "LWPOLYLINE":
            pts = [(float(p[0]), float(p[1])) for p in e.get_points("xy")]
            if len(pts) >= 2:
                tramos.append(pts)
        elif t == "POLYLINE":
            pts = [(float(v.dxf.location.x), float(v.dxf.location.y)) for v in e.vertices]
            if len(pts) >= 2:
                tramos.append(pts)
        elif t == "LINE":
            p1 = (float(e.dxf.start.x), float(e.dxf.start.y))
            p2 = (float(e.dxf.end.x), float(e.dxf.end.y))
            tramos.append([p1, p2])

    if not tramos:
        raise ValueError(f"No se encontró geometría válida para el eje en la capa '{capa_eje}'.")

    # Tomar el tramo principal o encadenar
    if len(tramos) == 1:
        pts = tramos[0]
    else:
        restantes = [list(t) for t in tramos]
        pts = restantes.pop(0)
        while restantes:
            fx, fy = pts[-1]
            best_i, best_d, inv = 0, float("inf"), False
            for idx, tr in enumerate(restantes):
                d1 = math.hypot(tr[0][0] - fx, tr[0][1] - fy)
                d2 = math.hypot(tr[-1][0] - fx, tr[-1][1] - fy)
                if d1 < best_d:
                    best_i, best_d, inv = idx, d1, False
                if d2 < best_d:
                    best_i, best_d, inv = idx, d2, True
            nxt = restantes.pop(best_i)
            if inv:
                nxt.reverse()
            pts.extend(nxt[1:] if best_d < 1.0 else nxt)

    return np.array(pts, dtype=np.float64)


def extraer_topografia_dxf(msp, capas_topo: Sequence[str]) -> np.ndarray:
    """Extrae nube XYZ de topografía de las capas configuradas (Z > 0)."""
    capas_set = {c.strip() for c in capas_topo if c.strip()}
    pts_3d: List[Tuple[float, float, float]] = []
    pts_2d: List[Tuple[float, float, float]] = []

    for e in msp:
        if e.dxf.layer not in capas_set:
            continue
        t = e.dxftype()
        if t == "POLYLINE":
            for v in e.vertices:
                loc = v.dxf.location
                if loc.z > 0.0:
                    pts_3d.append((float(loc.x), float(loc.y), float(loc.z)))
        elif t == "LWPOLYLINE":
            elev = float(e.dxf.elevation)
            if elev <= 0.0:
                continue
            xy = list(e.get_points("xy"))
            if len(xy) < 2:
                continue
            xs = [p[0] for p in xy]
            ys = [p[1] for p in xy]
            if math.hypot(max(xs) - min(xs), max(ys) - min(ys)) < 15.0:
                continue
            for x, y in xy:
                pts_2d.append((float(x), float(y), elev))
        elif t == "POINT":
            loc = e.dxf.location
            if loc.z > 0.0:
                pts_3d.append((float(loc.x), float(loc.y), float(loc.z)))

    if pts_3d and pts_2d:
        a3 = np.array(pts_3d, dtype=np.float64)
        a2 = np.array(pts_2d, dtype=np.float64)
        tree3 = cKDTree(a3[:, :2])
        d, idx = tree3.query(a2[:, :2], k=1)
        mask = (d > 100.0) | (np.abs(a2[:, 2] - a3[idx, 2]) <= 5.0)
        return np.vstack([a3, a2[mask]]) if np.any(mask) else a3
    if pts_3d:
        return np.array(pts_3d, dtype=np.float64)
    if pts_2d:
        return np.array(pts_2d, dtype=np.float64)
    raise ValueError(f"No se encontraron puntos topográficos con Z > 0 en {sorted(capas_set)}.")


def generar_mdt_y_cuencas(
    axis_pts: np.ndarray,
    topo_xyz: np.ndarray,
    area_min_ha: float,
    celda_m: float = 10.0,
    buffer_m: float = 350.0,
) -> Tuple[List[Dict[str, object]], np.ndarray, np.ndarray, np.ndarray]:
    """Genera un MDT regular, calcula direcciones D8, acumulación y detecta cruces con el eje."""
    xmin = float(np.min(axis_pts[:, 0])) - buffer_m
    xmax = float(np.max(axis_pts[:, 0])) + buffer_m
    ymin = float(np.min(axis_pts[:, 1])) - buffer_m
    ymax = float(np.max(axis_pts[:, 1])) + buffer_m

    # Filtrar topografía al entorno de la malla
    mask_box = (
        (topo_xyz[:, 0] >= xmin - 100)
        & (topo_xyz[:, 0] <= xmax + 100)
        & (topo_xyz[:, 1] >= ymin - 100)
        & (topo_xyz[:, 1] <= ymax + 100)
    )
    topo_sub = topo_xyz[mask_box] if np.sum(mask_box) > 50 else topo_xyz

    nx = max(20, int(math.ceil((xmax - xmin) / celda_m)))
    ny = max(20, int(math.ceil((ymax - ymin) / celda_m)))
    xs = np.linspace(xmin, xmax, nx)
    ys = np.linspace(ymin, ymax, ny)
    gx, gy = np.meshgrid(xs, ys)

    lin = LinearNDInterpolator(topo_sub[:, :2], topo_sub[:, 2])
    dem = lin(gx, gy)
    mask_nan = np.isnan(dem)
    if np.any(mask_nan):
        near = NearestNDInterpolator(topo_sub[:, :2], topo_sub[:, 2])
        dem[mask_nan] = near(gx[mask_nan], gy[mask_nan])

    # D8: vecinos (dr, dc, dist)
    vecinos = [
        (-1, 0, celda_m),
        (1, 0, celda_m),
        (0, -1, celda_m),
        (0, 1, celda_m),
        (-1, -1, celda_m * math.sqrt(2)),
        (-1, 1, celda_m * math.sqrt(2)),
        (1, -1, celda_m * math.sqrt(2)),
        (1, 1, celda_m * math.sqrt(2)),
    ]

    nrows, ncols = dem.shape
    flow_to = np.full((nrows, ncols), -1, dtype=np.int32)
    indegree = np.zeros((nrows, ncols), dtype=np.int32)

    for r in range(nrows):
        for c in range(ncols):
            z0 = dem[r, c]
            best_s = 0.0
            best_target = -1
            for dr, dc, dist in vecinos:
                rr, cc = r + dr, c + dc
                if 0 <= rr < nrows and 0 <= cc < ncols:
                    s = (z0 - dem[rr, cc]) / dist
                    if s > best_s:
                        best_s = s
                        best_target = rr * ncols + cc
            if best_target >= 0:
                flow_to[r, c] = best_target
                indegree[best_target // ncols, best_target % ncols] += 1

    # Orden topológico para acumulación de flujo
    acc = np.ones((nrows, ncols), dtype=np.int32)
    q = deque()
    for r in range(nrows):
        for c in range(ncols):
            if indegree[r, c] == 0:
                q.append((r, c))

    while q:
        r, c = q.popleft()
        tgt = flow_to[r, c]
        if tgt >= 0:
            tr, tc = tgt // ncols, tgt % ncols
            acc[tr, tc] += acc[r, c]
            indegree[tr, tc] -= 1
            if indegree[tr, tc] == 0:
                q.append((tr, tc))

    # Muestrear el eje cada celda_m/2 y localizar celdas de cruce con área >= area_min_ha
    diffs = np.diff(axis_pts, axis=0)
    pks_v = np.concatenate([[0.0], np.cumsum(np.hypot(diffs[:, 0], diffs[:, 1]))])
    pks_m = np.arange(0.0, pks_v[-1] + 1.0, max(2.0, celda_m * 0.5))
    ax_x = np.interp(pks_m, pks_v, axis_pts[:, 0])
    ax_y = np.interp(pks_m, pks_v, axis_pts[:, 1])

    celdas_min = max(5, int(round((area_min_ha * 10000.0) / (celda_m * celda_m))))

    # Construir lista inversa de padres para reconstruir cuencas
    padres: Dict[int, List[int]] = {}
    for r in range(nrows):
        for c in range(ncols):
            tgt = flow_to[r, c]
            if tgt >= 0:
                padres.setdefault(int(tgt), []).append(r * ncols + c)

    cruces_brutos: List[Tuple[float, int, int, int]] = []
    vistas = set()
    for pk_val, px, py in zip(pks_m, ax_x, ax_y):
        c = int(round((px - xmin) / celda_m))
        r = int(round((py - ymin) / celda_m))
        if 0 <= r < nrows and 0 <= c < ncols:
            cid = r * ncols + c
            if cid not in vistas and acc[r, c] >= celdas_min:
                vistas.add(cid)
                cruces_brutos.append((float(pk_val), r, c, int(acc[r, c])))

    # Agrupar cruces muy próximos (< 50 m en PK) quedándonos con el de mayor acumulación
    cruces_brutos.sort(key=lambda x: x[0])
    cruces_sel: List[Tuple[float, int, int, int]] = []
    for item in cruces_brutos:
        if cruces_sel and abs(item[0] - cruces_sel[-1][0]) < 50.0:
            if item[3] > cruces_sel[-1][3]:
                cruces_sel[-1] = item
        else:
            cruces_sel.append(item)

    cuencas_raw: List[Dict[str, object]] = []
    for idx_c, (pk_val, r0, c0, n_celdas) in enumerate(cruces_sel, start=1):
        seed = r0 * ncols + c0
        miembros = [seed]
        bfs = deque([(seed, 0.0)])
        dist_max = 0.0
        celda_lejana = seed
        while bfs:
            curr, d_acum = bfs.popleft()
            cr, cc = curr // ncols, curr % ncols
            for p_id in padres.get(curr, ()):
                pr, pc = p_id // ncols, p_id % ncols
                step = math.hypot((pr - cr) * celda_m, (pc - cc) * celda_m)
                nd = d_acum + step
                miembros.append(p_id)
                bfs.append((p_id, nd))
                if nd > dist_max:
                    dist_max = nd
                    celda_lejana = p_id

        area_ha = len(miembros) * (celda_m * celda_m) / 10000.0
        long_cauce_m = max(celda_m, dist_max)
        z_cruce = float(dem[r0, c0])
        z_cab = float(dem[celda_lejana // ncols, celda_lejana % ncols])
        pend_pct = max(0.5, 100.0 * abs(z_cab - z_cruce) / max(1.0, long_cauce_m))

        # Contorno aproximado de la cuenca (envolvente por ángulos desde el centroide o caja)
        pts_m = np.array([(xs[m % ncols], ys[m // ncols]) for m in miembros], dtype=np.float64)
        cx_m, cy_m = np.mean(pts_m[:, 0]), np.mean(pts_m[:, 1])
        angs = np.arctan2(pts_m[:, 1] - cy_m, pts_m[:, 0] - cx_m)
        bins = np.linspace(-math.pi, math.pi, 25)
        poly_xy: List[Tuple[float, float]] = []
        for b in range(len(bins) - 1):
            sel = pts_m[(angs >= bins[b]) & (angs < bins[b + 1])]
            if len(sel) > 0:
                d2 = np.hypot(sel[:, 0] - cx_m, sel[:, 1] - cy_m)
                pt_ext = sel[int(np.argmax(d2))]
                poly_xy.append((float(pt_ext[0]), float(pt_ext[1])))

        # Trazar cauce principal desde celda_lejana hasta seed
        cauce_xy: List[Tuple[float, float]] = []
        curr = celda_lejana
        pasos_guard = 0
        while curr >= 0 and pasos_guard < 5000:
            cauce_xy.append((float(xs[curr % ncols]), float(ys[curr // ncols])))
            if curr == seed:
                break
            curr = int(flow_to[curr // ncols, curr % ncols])
            pasos_guard += 1

        cuencas_raw.append(
            {
                "id": f"C-{idx_c:02d}",
                "pk": pk_val,
                "x": float(xs[c0]),
                "y": float(ys[r0]),
                "area_ha": area_ha,
                "long_cauce_m": long_cauce_m,
                "pend_pct": pend_pct,
                "poly_xy": poly_xy,
                "cauce_xy": cauce_xy,
            }
        )

    return cuencas_raw, dem, xs, ys


def calcular_caudal_5_2_ic(
    area_ha: float,
    long_cauce_m: float,
    pend_pct: float,
    pd_mm: float,
    i1_id: float,
    p0_mm: Optional[float],
    c_manual: Optional[float],
) -> Tuple[float, float]:
    """Calcula (tc_h, Q_m3s) según Norma 5.2-IC."""
    l_km = max(0.01, long_cauce_m / 1000.0)
    j_mm = max(0.001, pend_pct / 100.0)
    tc_h = max(0.0833, 0.3 * ((l_km / (j_mm ** 0.25)) ** 0.76))

    id_mm_h = pd_mm / 24.0
    exp_idf = (28.0 ** 0.1 - tc_h ** 0.1) / (28.0 ** 0.1 - 1.0)
    i_t = id_mm_h * (i1_id ** exp_idf)

    if c_manual is not None:
        c_esc = float(c_manual)
    else:
        p0 = float(p0_mm or 0.0)
        if pd_mm <= p0:
            c_esc = 0.0
        else:
            c_esc = ((pd_mm - p0) * (pd_mm + 23.0 * p0)) / ((pd_mm + 11.0 * p0) ** 2)

    q_m3s = (c_esc * i_t * area_ha) / 360.0
    return tc_h, q_m3s


def manning_triangular_normal(q_m3s: float, b_talud: float, s: float, n: float) -> Tuple[float, float]:
    """Devuelve (y_real_m, v_real_ms) para cuneta triangular simétrica b_talud·H:1V."""
    if q_m3s <= 0.0:
        return 0.0, 0.0
    coef_geom = b_talud * ((b_talud / (2.0 * math.sqrt(1.0 + b_talud ** 2))) ** (2.0 / 3.0))
    y_real = ((q_m3s * n) / ((s ** 0.5) * coef_geom)) ** (3.0 / 8.0)
    area = b_talud * (y_real ** 2)
    v_real = q_m3s / max(1e-12, area)
    return y_real, v_real


def manning_circular_parcial(d_m: float, llenado: float, s: float, n: float) -> Tuple[float, float]:
    """Devuelve (Q_m3s, v_ms) en sección circular parcialmente llena (h/D = llenado)."""
    h = llenado * d_m
    r = d_m / 2.0
    theta = 2.0 * math.acos(max(-1.0, min(1.0, (r - h) / r)))
    area = 0.5 * (r ** 2) * (theta - math.sin(theta))
    perim = r * theta
    rh = area / max(1e-9, perim)
    v = (1.0 / n) * (rh ** (2.0 / 3.0)) * (s ** 0.5)
    return area * v, v


def manning_circular_normal(
    q_m3s: float,
    d_m: float,
    s: float,
    n: float,
    llenado_max: float = 0.75,
) -> Optional[Tuple[float, float, float]]:
    """Devuelve (y_real_m, h_sobre_d, v_real_ms) para caudal Q en tubo circular.

    Retorna None si el caudal supera la capacidad del tubo al llenado máximo permitido.
    """
    if q_m3s <= 0.0:
        return 0.0, 0.0, 0.0
    # El caudal máximo en tubería circular ocurre hacia h/D ≈ 0.938 (tramo monótono creciente)
    hi = min(llenado_max, 0.938)
    q_cap, _ = manning_circular_parcial(d_m, hi, s, n)
    if q_cap < q_m3s:
        return None
    lo = 1e-6
    for _ in range(60):
        mid = 0.5 * (lo + hi)
        q_mid, _ = manning_circular_parcial(d_m, mid, s, n)
        if q_mid < q_m3s:
            lo = mid
        else:
            hi = mid
    llenado_real = 0.5 * (lo + hi)
    y_real = llenado_real * d_m
    r = d_m / 2.0
    theta = 2.0 * math.acos(max(-1.0, min(1.0, (r - y_real) / r)))
    area = 0.5 * (r ** 2) * (theta - math.sin(theta))
    v_real = q_m3s / max(1e-12, area)
    return y_real, llenado_real, v_real


def manning_marco_normal(
    q_m3s: float,
    ancho: float,
    alto: float,
    s: float,
    n: float,
    llenado_max: float = 0.75,
) -> Optional[Tuple[float, float, float]]:
    """Devuelve (y_real_m, h_sobre_H, v_real_ms) para caudal Q en marco rectangular."""
    if q_m3s <= 0.0:
        return 0.0, 0.0, 0.0
    hi = alto * llenado_max
    area_max = ancho * hi
    perim_max = ancho + 2.0 * hi
    q_cap = (1.0 / n) * area_max * ((area_max / perim_max) ** (2.0 / 3.0)) * (s ** 0.5)
    if q_cap < q_m3s:
        return None
    lo = 1e-6
    for _ in range(60):
        mid = 0.5 * (lo + hi)
        area_m = ancho * mid
        perim_m = ancho + 2.0 * mid
        q_mid = (1.0 / n) * area_m * ((area_m / perim_m) ** (2.0 / 3.0)) * (s ** 0.5)
        if q_mid < q_m3s:
            lo = mid
        else:
            hi = mid
    y_real = 0.5 * (lo + hi)
    v_real = q_m3s / max(1e-12, ancho * y_real)
    return y_real, y_real / alto, v_real


def predimensionar_obra(
    q_t25: float,
    q_t100: float,
    pend_pct: float,
    params: Dict[str, object],
) -> Tuple[str, str, str]:
    """Propone cuneta u ODT mediante calado y velocidad reales (Manning)."""
    s = max(0.005, pend_pct / 100.0)
    n_cun_tierra = float(params.get("n_cuneta_tierra") or 0.025)
    n_cun_horm = float(params.get("n_cuneta_hormigon") or 0.015)
    n_odt_horm = float(params.get("n_odt_hormigon") or 0.014)
    v_max_tierra = float(params.get("v_max_tierra") or 1.2)
    v_max_horm = float(params.get("v_max_hormigon") or 4.5)
    v_min = float(params.get("v_min_autolimpieza") or 0.6)
    d_min_mm = int(float(params.get("diametro_min_odt") or 600))
    resguardo = float(params.get("resguardo_cuneta") or 0.05)
    h_util = float(params.get("calado_util_cuneta") or 0.30)
    b_talud_tierra = float(params.get("talud_cuneta_tierra") or 1.5)
    b_talud_horm = float(params.get("talud_cuneta_hormigon") or 1.0)
    q_umbral_odt = float(params.get("q_umbral_odt") or 0.15)
    llenado_max = float(params.get("llenar_odt_max") or 0.75)

    q_diseno = max(0.0, q_t100, q_t25)
    h_total = h_util + resguardo

    # Mantener cuneta cuando el caudal es reducido y cabe con resguardo suficiente
    if q_diseno < q_umbral_odt:
        y_tierra, v_tierra = manning_triangular_normal(q_diseno, b_talud_tierra, s, n_cun_tierra)
        if y_tierra <= h_util and v_tierra <= v_max_tierra:
            resg_real = h_total - y_tierra
            return (
                "Cuneta en tierra",
                f"Triangular {b_talud_tierra:g}H:1V H={h_total:.2f}m (resg. {resguardo:.2f}m)",
                f"y_real={y_tierra:.3f} m (resg. {resg_real:.3f} m), v_real={v_tierra:.2f} m/s <= {v_max_tierra:.1f} m/s",
            )

        y_horm, v_horm = manning_triangular_normal(q_diseno, b_talud_horm, s, n_cun_horm)
        if y_horm <= h_util:
            resg_real = h_total - y_horm
            obs = f"y_real={y_horm:.3f} m (resg. {resg_real:.3f} m), v_real={v_horm:.2f} m/s"
            if v_horm > v_max_horm:
                obs += (
                    f" > {v_max_horm:.1f} m/s: prever escalonamiento/disipadores "
                    "o revestimiento de alta resistencia"
                )
            else:
                obs += f" <= {v_max_horm:.1f} m/s"
            return (
                "Cuneta hormigón",
                f"Triangular rev. {b_talud_horm:g}H:1V H={h_total:.2f}m (resg. {resguardo:.2f}m)",
                obs,
            )

    # ODT: buscar menor tubo circular >= d_min_mm con h/D <= llenado_max (no escalar por velocidad)
    for d_mm in DIAMETROS_COMERCIALES_MM:
        if d_mm < d_min_mm:
            continue
        res_tubo = manning_circular_normal(q_diseno, d_mm / 1000.0, s, n_odt_horm, llenado_max)
        if res_tubo is not None:
            y_real, llenado_real, v_real = res_tubo
            obs = (
                f"h/D={llenado_real:.2f} (<= {llenado_max:.2f}), "
                f"y_real={y_real:.3f} m, v_real={v_real:.2f} m/s"
            )
            if v_real > v_max_horm:
                obs += (
                    f" > {v_max_horm:.1f} m/s: prever escalonamiento/disipadores "
                    "o revestimiento de alta resistencia"
                )
            elif v_real < v_min:
                obs += f" (aviso: v_real<{v_min:.1f} m/s)"
            return "ODT", f"Tubo Ø {d_mm} mm HA", obs

    # Solo pasar a marco prefabricado HA si el caudal supera la capacidad del tubo Ø 2000 mm
    for ancho, alto in MARCOS_COMERCIALES_M:
        res_marco = manning_marco_normal(q_diseno, ancho, alto, s, n_odt_horm, llenado_max)
        if res_marco is not None:
            y_real, llenado_real, v_real = res_marco
            obs = (
                f"h/H={llenado_real:.2f} (<= {llenado_max:.2f}), "
                f"y_real={y_real:.3f} m, v_real={v_real:.2f} m/s"
            )
            if v_real > v_max_horm:
                obs += (
                    f" > {v_max_horm:.1f} m/s: prever escalonamiento/disipadores "
                    "o revestimiento de alta resistencia"
                )
            elif v_real < v_min:
                obs += f" (aviso: v_real<{v_min:.1f} m/s)"
            return "ODT", f"Marco HA {ancho:.1f}x{alto:.1f} m", obs

    return "ODT especial", "Marco doble / puente", "Caudal superior a marco 5.0x3.0 m"


def exportar_excel_resultados(
    ruta_excel_entrada: Path,
    ruta_excel_salida: Path,
    cuencas: Sequence[CuencaResultado],
    incluir_t500: bool,
) -> None:
    """Copia el libro de parámetros y rellena la hoja Resultados_Cuencas."""
    shutil.copy2(ruta_excel_entrada, ruta_excel_salida)
    wb = load_workbook(str(ruta_excel_salida))
    ws = wb[HOJA_RESULTADOS] if HOJA_RESULTADOS in wb.sheetnames else wb.create_sheet(HOJA_RESULTADOS)

    # Limpiar filas de ejemplo a partir de fila 3
    if ws.max_row >= 3:
        ws.delete_rows(3, ws.max_row - 2)

    cabeceras = [
        "ID Cuenca",
        "PK Cruce",
        "Área (ha)",
        "Long. cauce (m)",
        "Pendiente media (%)",
        "tc (h)",
        "Q T=25 (m³/s)",
        "Q T=100 (m³/s)",
    ]
    if incluir_t500:
        cabeceras.append("Q T=500 (m³/s)")
    cabeceras.extend(["Tipo obra propuesta", "Sección propuesta", "Observaciones"])

    for col_i, txt in enumerate(cabeceras, start=1):
        c = ws.cell(row=2, column=col_i, value=txt)
        c.font = Font(name="Arial", size=10, bold=True, color="000000")
        c.fill = PatternFill(start_color="E6E6E6", end_color="E6E6E6", fill_type="solid")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    borde = Border(
        left=Side(style="thin", color="000000"),
        right=Side(style="thin", color="000000"),
        top=Side(style="thin", color="000000"),
        bottom=Side(style="thin", color="000000"),
    )

    for row_i, cu in enumerate(cuencas, start=3):
        vals: List[object] = [
            cu.id_cuenca,
            formatear_pk(cu.pk_cruce),
            round(cu.area_ha, 2),
            round(cu.long_cauce_m, 1),
            round(cu.pendiente_pct, 2),
            round(cu.tc_h, 3),
            round(cu.q_t25, 3),
            round(cu.q_t100, 3),
        ]
        if incluir_t500:
            vals.append(round(cu.q_t500, 3) if cu.q_t500 is not None else None)
        vals.extend([cu.tipo_obra, cu.seccion_propuesta, cu.observaciones])

        for col_i, val in enumerate(vals, start=1):
            cel = ws.cell(row=row_i, column=col_i, value=val)
            cel.font = Font(name="Arial", size=10, color="000000")
            cel.border = borde

    for col_i in range(1, len(cabeceras) + 1):
        ws.column_dimensions[get_column_letter(col_i)].width = 20

    wb.save(str(ruta_excel_salida))


def exportar_dxf_cuencas(
    ruta_dxf_salida: Path,
    axis_pts: np.ndarray,
    cuencas: Sequence[CuencaResultado],
) -> None:
    """Exporta a DXF el eje, las cuencas delimitadas, cauces y puntos de cruce."""
    doc = ezdxf.new("R2010", setup=True)
    msp = doc.modelspace()

    for nombre, color in (
        ("EJE_CARRETERA", 1),
        ("CUENCAS_VERTIENTES", 3),
        ("LINEAS_ESCORRENTIA", 4),
        ("CRUCES_ODT_CUNETAS", 2),
    ):
        if nombre not in doc.layers:
            doc.layers.add(nombre, color=color)

    msp.add_lwpolyline(
        [(float(p[0]), float(p[1])) for p in axis_pts],
        dxfattribs={"layer": "EJE_CARRETERA"},
    )

    for cu in cuencas:
        if len(cu.poligono_xy) >= 3:
            msp.add_lwpolyline(cu.poligono_xy, close=True, dxfattribs={"layer": "CUENCAS_VERTIENTES"})
        if len(cu.cauce_xy) >= 2:
            msp.add_lwpolyline(cu.cauce_xy, dxfattribs={"layer": "LINEAS_ESCORRENTIA"})
        msp.add_circle((cu.x_cruce, cu.y_cruce), radius=5.0, dxfattribs={"layer": "CRUCES_ODT_CUNETAS"})
        msp.add_text(
            f"{cu.id_cuenca} ({formatear_pk(cu.pk_cruce)}) {cu.seccion_propuesta}",
            height=4.0,
            dxfattribs={"layer": "CRUCES_ODT_CUNETAS", "insert": (cu.x_cruce + 6.0, cu.y_cruce + 6.0)},
        )

    doc.saveas(str(ruta_dxf_salida))


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = argparse.ArgumentParser(
        description="Cálculo de drenaje superficial y ODTs según Norma 5.2-IC."
    )
    parser.add_argument("--excel", type=Path, default=EXCEL_DEFECTO, help="Ruta al Excel de parámetros.")
    parser.add_argument("--dxf", type=Path, default=None, help="Ruta opcional al DXF para sobreescribir el Excel.")
    parser.add_argument("--salidas", type=Path, default=CARPETA_SALIDAS_DEFECTO, help="Carpeta de salida.")

    args = parser.parse_args(argv)
    if not args.excel.is_file():
        print(f"[AVISO] No se encontró el archivo de parámetros: {args.excel}")
        return 0

    params, celdas = leer_parametros_excel(args.excel)
    ok, faltantes = validar_parametros(params, celdas, dxf_override=args.dxf)
    if not ok:
        print(
            f"[AVISO] Faltan parámetros obligatorios en '{args.excel}' (hoja '{HOJA_PARAMETROS}'):"
        )
        for item in faltantes:
            print(f"  - {item}")
        print("Rellena las celdas indicadas o pasa --dxf por línea de comandos y vuelve a ejecutar.")
        return 0

    ruta_dxf = args.dxf if args.dxf is not None else Path(str(params["archivo_dxf"]))
    if not ruta_dxf.is_file():
        print(f"[AVISO] El archivo DXF indicado no existe: {ruta_dxf}")
        return 0

    capa_eje = str(params["capa_eje"])
    capas_topo = [c.strip() for c in str(params["capas_topo"]).split(",") if c.strip()]
    pd_t25 = float(params["Pd_T25"])
    pd_t100 = float(params["Pd_T100"])
    pd_t500 = float(params["Pd_T500"]) if params.get("Pd_T500") is not None else None
    i1_id = float(params["I1_Id"])
    p0_mm = float(params["P0"]) if params.get("P0") is not None else None
    c_manual = float(params["C_manual"]) if params.get("C_manual") is not None else None
    area_min_ha = float(params.get("area_min_cuenca") or 0.5)

    doc_dxf = ezdxf.readfile(str(ruta_dxf))
    msp = doc_dxf.modelspace()
    axis_pts = extraer_eje_dxf(msp, capa_eje)
    topo_xyz = extraer_topografia_dxf(msp, capas_topo)

    cuencas_raw, _, _, _ = generar_mdt_y_cuencas(axis_pts, topo_xyz, area_min_ha=area_min_ha)

    resultados: List[CuencaResultado] = []
    for cu in cuencas_raw:
        tc_h, q25 = calcular_caudal_5_2_ic(
            float(cu["area_ha"]), float(cu["long_cauce_m"]), float(cu["pend_pct"]),
            pd_t25, i1_id, p0_mm, c_manual
        )
        _, q100 = calcular_caudal_5_2_ic(
            float(cu["area_ha"]), float(cu["long_cauce_m"]), float(cu["pend_pct"]),
            pd_t100, i1_id, p0_mm, c_manual
        )
        q500 = None
        if pd_t500 is not None:
            _, q500 = calcular_caudal_5_2_ic(
                float(cu["area_ha"]), float(cu["long_cauce_m"]), float(cu["pend_pct"]),
                pd_t500, i1_id, p0_mm, c_manual
            )
        tipo_obra, seccion, obs = predimensionar_obra(q25, q100, float(cu["pend_pct"]), params)
        resultados.append(
            CuencaResultado(
                id_cuenca=str(cu["id"]),
                pk_cruce=float(cu["pk"]),
                x_cruce=float(cu["x"]),
                y_cruce=float(cu["y"]),
                area_ha=float(cu["area_ha"]),
                long_cauce_m=float(cu["long_cauce_m"]),
                pendiente_pct=float(cu["pend_pct"]),
                tc_h=tc_h,
                q_t25=q25,
                q_t100=q100,
                q_t500=q500,
                tipo_obra=tipo_obra,
                seccion_propuesta=seccion,
                observaciones=obs,
                poligono_xy=list(cu["poly_xy"]),
                cauce_xy=list(cu["cauce_xy"]),
            )
        )

    os.makedirs(args.salidas, exist_ok=True)
    ruta_xlsx_out = args.salidas / "estudio_drenaje_DN.xlsx"
    ruta_dxf_out = args.salidas / "cuencas_y_cruces_5_2_IC.dxf"

    exportar_excel_resultados(args.excel, ruta_xlsx_out, resultados, incluir_t500=(pd_t500 is not None))
    exportar_dxf_cuencas(ruta_dxf_out, axis_pts, resultados)

    print(f"[OK] Cuencas analizadas: {len(resultados)}")
    print(f"[OK] Excel generado: {ruta_xlsx_out}")
    print(f"[OK] DXF generado: {ruta_dxf_out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
