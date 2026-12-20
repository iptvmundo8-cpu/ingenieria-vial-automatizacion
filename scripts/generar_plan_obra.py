#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Generador automático del Anejo de Plan de Obra (Programa de Trabajos) a partir de un archivo BC3 (FIEBDC-3).

Entradas:
  - Ruta al archivo ``.bc3`` por línea de comandos (opcional). Si no se indica,
    busca automáticamente el primer ``.bc3`` en ``entrada/``.
  - Plazo total de la obra en meses (``--meses``, o solicitado por consola).

Salidas en ``salidas/plan de obra/``:
  - ``plan_de_obra.xlsx``: libro Excel con tabla editable, fórmulas vivas,
    matriz de inversión mensual, acumulados (€ y %), diagrama de Gantt y Curva S.
  - ``gantt_plan_obra.png``: diagrama de Gantt en alta resolución (300 DPI).
  - ``curva_s_plan_obra.png``: gráfico combinado de inversión mensual y Curva S (300 DPI).
  - ``anejo_plan_obra.docx``: documento Word (Arial 11 pt, negro) con objeto,
    criterios de programación, tablas resumen/certificaciones y gráficos.
"""

from __future__ import annotations

import argparse
import math
import os
import re
import sys
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Tuple

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


COLOR_NEGRO = RGBColor(0x00, 0x00, 0x00)
COLOR_FONDO_CABECERA = "E6E6E6"
COLOR_FONDO_TOTAL = "F2F2F2"
COLOR_BORDE = "000000"


@dataclass
class CapituloBC3:
    """Capítulo extraído del presupuesto BC3 en su orden original."""

    orden: int
    codigo: str
    nombre: str
    importe_pem: float


@dataclass
class CapituloProgramado:
    """Capítulo con su programación mensual asignada."""

    orden: int
    codigo: str
    nombre: str
    importe_pem: float
    mes_inicio: int
    duracion: int
    nota_solapamiento: str
    categoria: str


# ---------------------------------------------------------------------------
# Utilidades de texto y formato
# ---------------------------------------------------------------------------


def normalizar_texto(texto: str) -> str:
    """Convierte a minúsculas y elimina tildes para comparación por palabras clave."""
    nfkd = unicodedata.normalize("NFKD", texto.lower())
    return "".join(c for c in nfkd if not unicodedata.combining(c))


def formatear_euros(valor: float) -> str:
    """Formatea un importe en estilo español (1.234,56 €)."""
    txt = f"{valor:,.2f}"
    return txt.replace(",", "X").replace(".", ",").replace("X", ".") + " €"


def formatear_porcentaje(valor: float) -> str:
    """Formatea un porcentaje (0..100) en estilo español."""
    return f"{valor:.2f}".replace(".", ",") + " %"


def parsear_float_bc3(texto: str) -> float:
    """Convierte cadenas numéricas de BC3 a float de forma segura."""
    limpio = texto.strip().replace(",", ".")
    if not limpio:
        return 0.0
    try:
        return float(limpio)
    except ValueError:
        return 0.0


# ---------------------------------------------------------------------------
# Lectura y análisis de archivos BC3 (FIEBDC-3)
# ---------------------------------------------------------------------------


def leer_texto_bc3(ruta_bc3: Path) -> Tuple[str, str]:
    """Lee un archivo BC3 probando cp1252 con respaldo a utf-8 y latin-1."""
    raw = ruta_bc3.read_bytes()
    for codificacion in ("cp1252", "utf-8", "latin-1"):
        try:
            return raw.decode(codificacion), codificacion
        except UnicodeDecodeError:
            continue
    return raw.decode("latin-1", errors="replace"), "latin-1"


def extraer_registros_bc3(contenido: str) -> List[List[str]]:
    """Agrupa líneas multilínea y devuelve registros ~TIPO|campos...|."""
    registros_brutos: List[str] = []
    actual: List[str] = []

    for linea in contenido.splitlines():
        if linea.startswith("~"):
            if actual:
                registros_brutos.append("\n".join(actual))
            actual = [linea]
        else:
            if actual:
                actual.append(linea)

    if actual:
        registros_brutos.append("\n".join(actual))

    return [reg.split("|") for reg in registros_brutos if reg.strip()]


def parsear_bc3(ruta_bc3: Path) -> Tuple[str, List[CapituloBC3], str]:
    """Extrae el título de la obra y la lista ordenada de capítulos con su PEM."""
    contenido, codificacion = leer_texto_bc3(ruta_bc3)
    registros = extraer_registros_bc3(contenido)

    conceptos: Dict[str, Tuple[str, float]] = {}
    orden_conceptos: List[str] = []
    descomposiciones: Dict[str, List[Tuple[str, float, float]]] = {}
    raiz_codigo: Optional[str] = None

    for campos in registros:
        tipo = campos[0].strip()
        if tipo == "~C" and len(campos) >= 5:
            codigo = campos[1].strip()
            resumen = " ".join(campos[3].split()).strip()
            precio = parsear_float_bc3(campos[4])
            if codigo not in conceptos:
                orden_conceptos.append(codigo)
            conceptos[codigo] = (resumen, precio)
            if codigo.endswith("##") and raiz_codigo is None:
                raiz_codigo = codigo

        elif tipo == "~D" and len(campos) >= 3:
            padre = campos[1].strip()
            bloque = campos[2].strip()
            hijos: List[Tuple[str, float, float]] = descomposiciones.get(padre, [])
            partes = [p for p in bloque.split("\\") if p != "" or len(bloque.split("\\")) > 1]
            # En FIEBDC-3 cada hijo se expresa en ternas: codigo\factor\cantidad\
            tokens = bloque.split("\\")
            idx = 0
            while idx + 2 < len(tokens):
                cod_hijo = tokens[idx].strip()
                factor = parsear_float_bc3(tokens[idx + 1]) if tokens[idx + 1].strip() else 1.0
                cantidad = parsear_float_bc3(tokens[idx + 2]) if tokens[idx + 2].strip() else 1.0
                if cod_hijo:
                    hijos.append((cod_hijo, factor if factor != 0 else 1.0, cantidad))
                idx += 3
            if hijos:
                descomposiciones[padre] = hijos

    # Si no se detectó raíz ## en ~C, buscar padre con ## en ~D
    if raiz_codigo is None:
        for padre in descomposiciones:
            if padre.endswith("##"):
                raiz_codigo = padre
                break

    memo_coste: Dict[str, float] = {}

    def calcular_coste(codigo: str, visitados: Optional[set] = None) -> float:
        if codigo in memo_coste:
            return memo_coste[codigo]
        if visitados is None:
            visitados = set()
        if codigo in visitados:
            return 0.0
        visitados = visitados | {codigo}

        hijos = descomposiciones.get(codigo, [])
        if hijos:
            total = 0.0
            for cod_h, factor, cant in hijos:
                total += calcular_coste(cod_h, visitados) * factor * cant
            if total > 0.0:
                memo_coste[codigo] = total
                return total

        precio_c = conceptos.get(codigo, ("", 0.0))[1]
        memo_coste[codigo] = precio_c
        return precio_c

    titulo_obra = ruta_bc3.stem.replace("_", " ").strip()
    if raiz_codigo and raiz_codigo in conceptos and conceptos[raiz_codigo][0]:
        titulo_obra = conceptos[raiz_codigo][0]

    codigos_capitulos: List[str] = []
    if raiz_codigo and raiz_codigo in descomposiciones:
        for cod_h, _, _ in descomposiciones[raiz_codigo]:
            if cod_h not in codigos_capitulos:
                codigos_capitulos.append(cod_h)

    # Respaldo si el BC3 no tiene raíz ## explícita: tomar conceptos terminados en # en orden de aparición
    if not codigos_capitulos:
        for cod in orden_conceptos:
            if cod.endswith("#") and not cod.endswith("##"):
                codigos_capitulos.append(cod)

    capitulos: List[CapituloBC3] = []
    for i, cod in enumerate(codigos_capitulos, start=1):
        nombre_raw, precio_raw = conceptos.get(cod, (cod.rstrip("#"), 0.0))
        importe = calcular_coste(cod)
        if importe <= 0.0 and precio_raw > 0.0:
            importe = precio_raw
        codigo_limpio = cod.rstrip("#").strip() or f"CAP{i:02d}"
        nombre_limpio = nombre_raw or f"Capítulo {codigo_limpio}"
        capitulos.append(
            CapituloBC3(
                orden=i,
                codigo=codigo_limpio,
                nombre=nombre_limpio,
                importe_pem=round(importe, 2),
            )
        )

    return titulo_obra, capitulos, codificacion


# ---------------------------------------------------------------------------
# Lógica de programación y solapamientos de obra civil
# ---------------------------------------------------------------------------


def clasificar_capitulo(nombre: str, indice: int, total: int) -> str:
    """Clasifica el rol constructivo de un capítulo según su denominación y posición."""
    t = normalizar_texto(nombre)

    # Capítulos transversales (durante toda o casi toda la obra)
    if any(
        kw in t
        for kw in (
            "seguridad y salud",
            "seguridad",
            "gestion de residuos",
            "residuos",
            "rcd",
            "control de calidad",
            "ensayos",
            "senalizacion",
        )
    ):
        return "transversal"

    # Capítulos finales (pruebas, limpieza, remates)
    if any(
        kw in t
        for kw in (
            "limpieza",
            "remate",
            "acabado",
            "pruebas",
            "prueba hidraulica",
            "puesta en marcha",
            "restitucion",
            "jardineria",
            "varios",
        )
    ) and indice >= max(1, total - 2):
        return "final"

    # Capítulos iniciales de arranque
    if indice == 0 or any(
        kw in t
        for kw in (
            "actuaciones previas",
            "trabajos previos",
            "previos",
            "demolicion",
            "desbroce",
            "replanteo",
            "movimiento de tierras",
            "excavacion",
            "zanja",
        )
    ):
        return "inicial" if indice <= 1 else "ejecucion"

    # Capítulos de relleno / reposición / firmes que solapan con tubería/zanjas
    if any(
        kw in t
        for kw in (
            "relleno",
            "compactacion",
            "reposicion",
            "firme",
            "paviment",
            "asfalt",
            "aglomerado",
        )
    ):
        return "solapado"

    return "ejecucion"


def programar_capitulos(capitulos: Sequence[CapituloBC3], meses: int) -> List[CapituloProgramado]:
    """Distribuye los capítulos en 1..meses respetando orden, solapamientos y equilibrio mensual."""
    n = len(capitulos)
    if n == 0:
        return []

    if meses == 1:
        return [
            CapituloProgramado(
                orden=c.orden,
                codigo=c.codigo,
                nombre=c.nombre,
                importe_pem=c.importe_pem,
                mes_inicio=1,
                duracion=1,
                nota_solapamiento="Obra concentrada en un único mes de ejecución.",
                categoria="unico",
            )
            for c in capitulos
        ]

    categorias = [clasificar_capitulo(c.nombre, idx, n) for idx, c in enumerate(capitulos)]
    secuenciales_idx = [i for i, cat in enumerate(categorias) if cat != "transversal"]
    pem_secuencial = sum(max(capitulos[i].importe_pem, 1.0) for i in secuenciales_idx)

    # Calcular duraciones objetivo ponderadas por importe PEM
    duraciones: List[int] = [1] * n
    inicios: List[int] = [1] * n
    notas: List[str] = [""] * n

    # 1. Asignar duraciones a capítulos transversales
    for i, cat in enumerate(categorias):
        if cat == "transversal":
            if meses >= 4:
                duraciones[i] = meses
                inicios[i] = 1
                notas[i] = "Transversal durante toda la obra (acompaña la ejecución completa)."
            else:
                duraciones[i] = meses
                inicios[i] = 1
                notas[i] = "Transversal durante toda la obra."

    # 2. Asignar duraciones a capítulos secuenciales/solapados proporcionalmente al PEM
    m_seq = len(secuenciales_idx)
    if m_seq > 0:
        # Factor de solapamiento total: en obra civil la suma de duraciones de capítulos
        # secuenciales suele ser ~1.35x a 1.65x el plazo total por el avance por tramos.
        presupuesto_meses_seq = max(m_seq, int(round(meses * 1.65)))
        for idx_pos, i in enumerate(secuenciales_idx):
            cat = categorias[i]
            peso = max(capitulos[i].importe_pem, 1.0) / pem_secuencial
            dur_raw = peso * presupuesto_meses_seq
            if cat == "final":
                dur = max(1, min(max(1, meses // 4), round(dur_raw)))
            elif cat == "inicial" and idx_pos == 0:
                dur = max(1, min(max(1, round(meses * 0.35)), round(dur_raw)))
            else:
                dur = max(1, min(meses, math.ceil(dur_raw) if peso >= 0.10 else round(dur_raw)))
            duraciones[i] = dur

        # 3. Colocar inicios respetando estrictamente el orden original y aplicando solapamientos
        # El primer capítulo no transversal arranca en el mes 1.
        fin_anterior = 1
        inicio_anterior = 1
        for pos, i in enumerate(secuenciales_idx):
            cat = categorias[i]
            dur = duraciones[i]

            if pos == 0:
                ini = 1
                notas[i] = "Arranque de obra en el mes 1 (partidas iniciales)."
            elif cat == "final":
                # Termina exactamente en el mes final
                ini = max(inicio_anterior, meses - dur + 1)
                if ini > fin_anterior:
                    ini = fin_anterior
                dur = min(dur, meses - ini + 1)
                duraciones[i] = max(1, dur)
                notas[i] = "Fase final de pruebas, limpieza y remates hasta la finalización."
            elif cat == "solapado":
                # Solapa aprox. al 40% del capítulo anterior (ej. rellenos/reposición tras tubería)
                solape = max(1, duraciones[secuenciales_idx[pos - 1]] // 2)
                ini = max(inicio_anterior, fin_anterior - solape + 1)
                ini = min(ini, max(1, meses - dur + 1))
                notas[i] = "Solapado con el capítulo precedente (avance por tramos/frentes)."
            else:
                # Avance escalonado manteniendo secuencia de inicio no decreciente
                restantes = m_seq - pos
                # Estimar inicio progresivo entre el anterior y el final disponible
                if pos == m_seq - 1:
                    ini = max(inicio_anterior, meses - dur + 1)
                else:
                    paso = max(1, math.floor((meses - inicio_anterior) / max(1, restantes)))
                    # Permitir solape lógico si el capítulo anterior dura >= 2 meses
                    dur_prev = duraciones[secuenciales_idx[pos - 1]]
                    if dur_prev >= 2:
                        ini = min(fin_anterior, inicio_anterior + max(1, dur_prev // 2))
                    else:
                        ini = min(meses, inicio_anterior + paso)
                    ini = max(inicio_anterior, min(ini, meses - dur + 1))

                if ini <= fin_anterior and pos > 0:
                    notas[i] = "Inicio solapado parcialmente con el capítulo anterior."
                else:
                    notas[i] = "Ejecución secuencial tras el capítulo precedente."

            inicios[i] = max(1, min(ini, meses))
            duraciones[i] = max(1, min(duraciones[i], meses - inicios[i] + 1))
            inicio_anterior = inicios[i]
            fin_anterior = inicios[i] + duraciones[i] - 1

    # 4. Garantizar que ningún mes quede vacío (inversión = 0)
    meses_cubiertos = set()
    for i in range(n):
        for m in range(inicios[i], inicios[i] + duraciones[i]):
            meses_cubiertos.add(m)

    for m in range(1, meses + 1):
        if m not in meses_cubiertos:
            # Extender el capítulo secuencial más cercano anterior que pueda cubrir el mes m
            candidatos = [i for i in range(n) if inicios[i] <= m]
            elegido = max(candidatos, key=lambda idx: inicios[idx] + duraciones[idx]) if candidatos else 0
            if inicios[elegido] > m:
                diff = inicios[elegido] - m
                inicios[elegido] = m
                duraciones[elegido] = min(meses - m + 1, duraciones[elegido] + diff)
            else:
                duraciones[elegido] = max(duraciones[elegido], m - inicios[elegido] + 1)
            meses_cubiertos.add(m)

    # 5. Evitar desproporción extrema en algún mes (si un mes concentra > 45% del PEM y plazo >= 4)
    if meses >= 4 and m_seq >= 2:
        total_pem = sum(c.importe_pem for c in capitulos)
        if total_pem > 0:
            for _ in range(3):
                carga_mes = [0.0] * meses
                for i in range(n):
                    cuota = capitulos[i].importe_pem / duraciones[i]
                    for m in range(inicios[i], inicios[i] + duraciones[i]):
                        carga_mes[m - 1] += cuota
                max_m = max(range(meses), key=lambda k: carga_mes[k])
                if carga_mes[max_m] / total_pem <= 0.45:
                    break
                # Buscar el capítulo de mayor cuota en ese mes y alargarlo 1 mes si cabe
                activos = [
                    i
                    for i in secuenciales_idx
                    if inicios[i] <= max_m + 1 < inicios[i] + duraciones[i]
                ]
                if not activos:
                    break
                mayor = max(activos, key=lambda idx: capitulos[idx].importe_pem / duraciones[idx])
                if inicios[mayor] + duraciones[mayor] <= meses:
                    duraciones[mayor] += 1
                elif inicios[mayor] > 1:
                    inicios[mayor] -= 1
                    duraciones[mayor] += 1
                else:
                    break

    return [
        CapituloProgramado(
            orden=capitulos[i].orden,
            codigo=capitulos[i].codigo,
            nombre=capitulos[i].nombre,
            importe_pem=capitulos[i].importe_pem,
            mes_inicio=inicios[i],
            duracion=duraciones[i],
            nota_solapamiento=notas[i],
            categoria=categorias[i],
        )
        for i in range(n)
    ]


def calcular_matriz_mensual(
    programados: Sequence[CapituloProgramado], meses: int
) -> Tuple[List[List[float]], List[float], List[float], List[float], List[float]]:
    """Calcula la matriz de inversión mensual y los totales/acumulados para gráficos y Word."""
    matriz: List[List[float]] = []
    totales_mes = [0.0] * meses

    for cap in programados:
        fila = [0.0] * meses
        cuota = cap.importe_pem / cap.duracion
        for m in range(cap.mes_inicio, cap.mes_inicio + cap.duracion):
            fila[m - 1] = cuota
            totales_mes[m - 1] += cuota
        matriz.append(fila)

    total_pem = sum(cap.importe_pem for cap in programados)
    pct_mes = [(t / total_pem * 100.0) if total_pem > 0 else 0.0 for t in totales_mes]

    acum_eur: List[float] = []
    acum_pct: List[float] = []
    suma = 0.0
    for t in totales_mes:
        suma += t
        acum_eur.append(suma)
        acum_pct.append((suma / total_pem * 100.0) if total_pem > 0 else 0.0)

    return matriz, totales_mes, pct_mes, acum_eur, acum_pct


# ---------------------------------------------------------------------------
# Generación de gráficos PNG (300 DPI)
# ---------------------------------------------------------------------------


def generar_png_gantt(
    programados: Sequence[CapituloProgramado],
    meses: int,
    titulo_obra: str,
    ruta_png: Path,
) -> None:
    """Genera el diagrama de Gantt en alta resolución."""
    n = len(programados)
    alto = max(4.2, 1.4 + 0.58 * n)
    fig, ax = plt.subplots(figsize=(11.5, alto), dpi=300)

    colores_cat = {
        "inicial": "#2B5B84",
        "ejecucion": "#1F77B4",
        "solapado": "#2E8B57",
        "transversal": "#D97706",
        "final": "#6B4C9A",
        "unico": "#2B5B84",
    }

    y_pos = list(range(n))
    for idx, cap in enumerate(programados):
        color = colores_cat.get(cap.categoria, "#1F77B4")
        ax.barh(
            idx,
            cap.duracion,
            left=cap.mes_inicio - 1,
            height=0.58,
            color=color,
            edgecolor="#1E293B",
            linewidth=0.7,
            alpha=0.92,
        )
        etiqueta_barra = f"{formatear_euros(cap.importe_pem)} ({cap.duracion} m)"
        centro_x = (cap.mes_inicio - 1) + cap.duracion / 2.0
        if cap.duracion >= max(2, meses * 0.25):
            ax.text(
                centro_x,
                idx,
                etiqueta_barra,
                va="center",
                ha="center",
                color="white",
                fontsize=8,
                fontweight="bold",
            )
        else:
            x_texto = cap.mes_inicio - 1 + cap.duracion + 0.08
            ha = "left"
            if x_texto > meses - 0.8:
                x_texto = cap.mes_inicio - 1 - 0.08
                ha = "right"
            ax.text(
                x_texto,
                idx,
                etiqueta_barra,
                va="center",
                ha=ha,
                color="#1E293B",
                fontsize=7.8,
                fontweight="bold",
            )

    etiquetas_y = [
        f"{c.codigo} - {c.nombre[:42] + ('…' if len(c.nombre) > 42 else '')}" for c in programados
    ]
    ax.set_yticks(y_pos)
    ax.set_yticklabels(etiquetas_y, fontsize=8.8)
    ax.invert_yaxis()

    ax.set_xlim(0, meses)
    ax.set_xticks(range(0, meses + 1))
    ax.set_xticklabels([f"M{m}" if m > 0 else "Inicio" for m in range(0, meses + 1)], fontsize=8.8)
    ax.set_xlabel("Plazo de ejecución (meses)", fontsize=9.5, fontweight="bold")
    ax.set_title(f"Diagrama de Gantt — {titulo_obra}", fontsize=11.5, fontweight="bold", pad=12)
    ax.grid(axis="x", linestyle="--", alpha=0.45, color="#64748B")
    ax.set_axisbelow(True)

    # Leyenda limpia solo con las categorías presentes
    nombres_leyenda = {
        "inicial": "Arranque / Inicial",
        "ejecucion": "Ejecución principal",
        "solapado": "Solapado por tramos",
        "transversal": "Transversal",
        "final": "Pruebas y remates",
    }
    handles = []
    vistos = set()
    for cap in programados:
        if cap.categoria in nombres_leyenda and cap.categoria not in vistos:
            vistos.add(cap.categoria)
            handles.append(
                plt.Rectangle(
                    (0, 0),
                    1,
                    1,
                    facecolor=colores_cat[cap.categoria],
                    edgecolor="#1E293B",
                    label=nombres_leyenda[cap.categoria],
                )
            )
    if handles:
        ax.legend(handles=handles, loc="upper center", bbox_to_anchor=(0.5, -0.14), ncol=len(handles), frameon=False, fontsize=8.2)

    plt.tight_layout()
    fig.savefig(ruta_png, dpi=300, bbox_inches="tight")
    plt.close(fig)


def generar_png_curva_s(
    totales_mes: Sequence[float],
    acum_pct: Sequence[float],
    meses: int,
    titulo_obra: str,
    ruta_png: Path,
) -> None:
    """Genera el gráfico combinado de certificación mensual (€) y Curva S (%)."""
    fig, ax1 = plt.subplots(figsize=(10.5, 5.2), dpi=300)
    x = list(range(1, meses + 1))

    barras = ax1.bar(
        x,
        totales_mes,
        width=0.55,
        color="#3B82F6",
        edgecolor="#1E3A8A",
        alpha=0.82,
        label="Inversión mensual (€)",
    )
    ax1.set_xlabel("Mes de obra", fontsize=9.5, fontweight="bold")
    ax1.set_ylabel("Inversión mensual (€)", fontsize=9.5, fontweight="bold", color="#1E3A8A")
    ax1.tick_params(axis="y", labelcolor="#1E3A8A")
    ax1.yaxis.set_major_formatter(mticker.FuncFormatter(lambda val, _: f"{val:,.0f} €".replace(",", ".")))
    ax1.set_xticks(x)
    ax1.set_xticklabels([f"Mes {m}" for m in x], fontsize=8.8)
    ax1.grid(axis="y", linestyle="--", alpha=0.4, color="#94A3B8")
    ax1.set_axisbelow(True)

    max_barra = max(totales_mes) if totales_mes else 1.0
    ax1.set_ylim(0, max_barra * 1.25 if max_barra > 0 else 1.0)

    for b, val in zip(barras, totales_mes):
        if val >= max_barra * 0.25:
            ax1.text(
                b.get_x() + b.get_width() / 2.0,
                b.get_height() * 0.5,
                f"{val:,.0f} €".replace(",", "."),
                ha="center",
                va="center",
                fontsize=7.8,
                fontweight="bold",
                color="white",
            )
        else:
            ax1.text(
                b.get_x() + b.get_width() / 2.0,
                b.get_height() + max_barra * 0.02,
                f"{val:,.0f} €".replace(",", "."),
                ha="center",
                va="bottom",
                fontsize=7.6,
                color="#1E3A8A",
            )

    ax2 = ax1.twinx()
    ax2.plot(
        x,
        acum_pct,
        color="#DC2626",
        marker="o",
        linewidth=2.4,
        markersize=6,
        label="Inversión acumulada (% - Curva S)",
    )
    ax2.set_ylabel("Inversión acumulada (%)", fontsize=9.5, fontweight="bold", color="#B91C1C")
    ax2.tick_params(axis="y", labelcolor="#B91C1C")
    ax2.set_ylim(0, 112)
    ax2.yaxis.set_major_formatter(mticker.PercentFormatter(xmax=100))

    for xi, pct in zip(x, acum_pct):
        ax2.annotate(
            f"{pct:.1f}%".replace(".", ","),
            xy=(xi, pct),
            xytext=(0, 9),
            textcoords="offset points",
            ha="center",
            fontsize=7.8,
            fontweight="bold",
            color="#991B1B",
            bbox=dict(boxstyle="round,pad=0.15", facecolor="white", edgecolor="none", alpha=0.8),
        )

    ax1.set_title(f"Curva S e Inversión Mensual — {titulo_obra}", fontsize=11.5, fontweight="bold", pad=12)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)

    plt.tight_layout()
    fig.savefig(ruta_png, dpi=300, bbox_inches="tight")
    plt.close(fig)


# ---------------------------------------------------------------------------
# Generación de Excel con fórmulas vivas (salidas/plan_de_obra.xlsx)
# ---------------------------------------------------------------------------


def generar_excel(
    programados: Sequence[CapituloProgramado],
    meses: int,
    titulo_obra: str,
    ruta_xlsx: Path,
) -> None:
    """Genera salidas/plan_de_obra.xlsx con tabla editable, fórmulas vivas y gráficos."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Plan de Obra"

    fuente_titulo = Font(name="Arial", size=13, bold=True, color="000000")
    fuente_sub = Font(name="Arial", size=10, italic=True, color="333333")
    fuente_cab = Font(name="Arial", size=10, bold=True, color="000000")
    fuente_celda = Font(name="Arial", size=10, color="000000")
    fuente_total = Font(name="Arial", size=10, bold=True, color="000000")
    fuente_editable = Font(name="Arial", size=10, bold=False, color="000080")

    relleno_cab = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    relleno_total = PatternFill(start_color="EDEDED", end_color="EDEDED", fill_type="solid")
    relleno_edit = PatternFill(start_color="FFF9DB", end_color="FFF9DB", fill_type="solid")

    borde_fino = Border(
        left=Side(style="thin", color="000000"),
        right=Side(style="thin", color="000000"),
        top=Side(style="thin", color="000000"),
        bottom=Side(style="thin", color="000000"),
    )

    ws["A1"] = f"PLAN DE OBRA (PROGRAMA DE TRABAJOS) — {titulo_obra}"
    ws["A1"].font = fuente_titulo
    ws["A2"] = (
        f"Plazo total: {meses} meses | Celdas en amarillo/azul son editables: "
        "al modificar Importe PEM, Mes Inicio o Duración se recalculan matriz, acumulados y gráficos."
    )
    ws["A2"].font = fuente_sub

    fila_cab = 4
    col_ini_mes = 8  # Columna H = Mes 1
    col_fin_mes = col_ini_mes + meses - 1
    col_offset_gantt = col_fin_mes + 1  # Columna auxiliar para gráfico Gantt vivo (=MesInicio-1)

    encabezados = [
        "Orden",
        "Código",
        "Capítulo",
        "Importe PEM (€)",
        "Mes Inicio",
        "Duración (meses)",
        "Nota de solapamiento asumido",
    ] + [f"Mes {m}" for m in range(1, meses + 1)] + ["Inicio-1 (Gantt)"]

    for col_idx, texto in enumerate(encabezados, start=1):
        celda = ws.cell(row=fila_cab, column=col_idx, value=texto)
        celda.font = fuente_cab
        celda.fill = relleno_cab
        celda.border = borde_fino
        celda.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[fila_cab].height = 28

    fila_primera_cap = fila_cab + 1
    fila_ultima_cap = fila_primera_cap + len(programados) - 1

    for idx, cap in enumerate(programados):
        r = fila_primera_cap + idx
        c_ord = ws.cell(row=r, column=1, value=cap.orden)
        c_cod = ws.cell(row=r, column=2, value=cap.codigo)
        c_nom = ws.cell(row=r, column=3, value=cap.nombre)
        c_pem = ws.cell(row=r, column=4, value=cap.importe_pem)
        c_ini = ws.cell(row=r, column=5, value=cap.mes_inicio)
        c_dur = ws.cell(row=r, column=6, value=cap.duracion)
        c_not = ws.cell(row=r, column=7, value=cap.nota_solapamiento)

        for c in (c_ord, c_cod, c_nom, c_pem, c_ini, c_dur, c_not):
            c.font = fuente_celda
            c.border = borde_fino

        c_ord.alignment = Alignment(horizontal="center", vertical="center")
        c_cod.alignment = Alignment(horizontal="center", vertical="center")
        c_nom.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        c_not.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

        # Campos editables destacados
        for c_ed in (c_pem, c_ini, c_dur):
            c_ed.font = fuente_editable
            c_ed.fill = relleno_edit

        c_pem.number_format = "#,##0.00 €"
        c_pem.alignment = Alignment(horizontal="right", vertical="center")
        c_ini.number_format = "0"
        c_ini.alignment = Alignment(horizontal="center", vertical="center")
        c_dur.number_format = "0"
        c_dur.alignment = Alignment(horizontal="center", vertical="center")

        # Matriz de inversión mensual con fórmulas vivas
        for m in range(1, meses + 1):
            col_m = col_ini_mes + m - 1
            celda_m = ws.cell(
                row=r,
                column=col_m,
                value=f"=IF(AND({m}>=$E{r},{m}<$E{r}+$F{r}),$D{r}/$F{r},0)",
            )
            celda_m.font = fuente_celda
            celda_m.border = borde_fino
            celda_m.number_format = "#,##0.00 €"
            celda_m.alignment = Alignment(horizontal="right", vertical="center")

        # Columna auxiliar viva para gráfico Gantt
        c_aux = ws.cell(row=r, column=col_offset_gantt, value=f"=MAX(0,E{r}-1)")
        c_aux.font = fuente_celda
        c_aux.border = borde_fino
        c_aux.number_format = "0"
        c_aux.alignment = Alignment(horizontal="center", vertical="center")

    # Filas de totales y acumulados (con fórmulas vivas)
    fila_total_mes = fila_ultima_cap + 1
    fila_pct_mes = fila_ultima_cap + 2
    fila_acum_eur = fila_ultima_cap + 3
    fila_acum_pct = fila_ultima_cap + 4

    etiquetas_resumen = [
        (fila_total_mes, "TOTAL MENSUAL (€)", "#,##0.00 €"),
        (fila_pct_mes, "PORCENTAJE MENSUAL (%)", "0.00%"),
        (fila_acum_eur, "INVERSIÓN ACUMULADA (€)", "#,##0.00 €"),
        (fila_acum_pct, "INVERSIÓN ACUMULADA (%)", "0.00%"),
    ]

    # Total PEM en columna D
    celda_total_pem = ws.cell(
        row=fila_total_mes,
        column=4,
        value=f"=SUM(D{fila_primera_cap}:D{fila_ultima_cap})",
    )
    celda_total_pem.font = fuente_total
    celda_total_pem.fill = relleno_total
    celda_total_pem.border = borde_fino
    celda_total_pem.number_format = "#,##0.00 €"
    celda_total_pem.alignment = Alignment(horizontal="right", vertical="center")

    for r_res, titulo_res, fmt_res in etiquetas_resumen:
        ws.merge_cells(start_row=r_res, start_column=1, end_row=r_res, end_column=3)
        for c_i in range(1, col_fin_mes + 1):
            ws.cell(row=r_res, column=c_i).border = borde_fino
            ws.cell(row=r_res, column=c_i).fill = relleno_total
            ws.cell(row=r_res, column=c_i).font = fuente_total
        c_lbl = ws.cell(row=r_res, column=1, value=titulo_res)
        c_lbl.alignment = Alignment(horizontal="left", vertical="center")

        for m in range(1, meses + 1):
            col_m = col_ini_mes + m - 1
            col_let = get_column_letter(col_m)
            col_prev_let = get_column_letter(col_m - 1)
            if r_res == fila_total_mes:
                formula = f"=SUM({col_let}{fila_primera_cap}:{col_let}{fila_ultima_cap})"
            elif r_res == fila_pct_mes:
                formula = f"=IF($D${fila_total_mes}>0,{col_let}{fila_total_mes}/$D${fila_total_mes},0)"
            elif r_res == fila_acum_eur:
                if m == 1:
                    formula = f"={col_let}{fila_total_mes}"
                else:
                    formula = f"={col_prev_let}{fila_acum_eur}+{col_let}{fila_total_mes}"
            else:  # fila_acum_pct
                formula = f"=IF($D${fila_total_mes}>0,{col_let}{fila_acum_eur}/$D${fila_total_mes},0)"

            c_val = ws.cell(row=r_res, column=col_m, value=formula)
            c_val.number_format = fmt_res
            c_val.alignment = Alignment(horizontal="right", vertical="center")

    # Ajustar anchos de columna
    anchos = {
        1: 8,
        2: 11,
        3: 38,
        4: 17,
        5: 12,
        6: 16,
        7: 40,
    }
    for col_i, ancho in anchos.items():
        ws.column_dimensions[get_column_letter(col_i)].width = ancho
    for m in range(1, meses + 1):
        ws.column_dimensions[get_column_letter(col_ini_mes + m - 1)].width = 14
    ws.column_dimensions[get_column_letter(col_offset_gantt)].width = 14
    ws.column_dimensions[get_column_letter(col_offset_gantt)].hidden = True

    # -----------------------------------------------------------------------
    # Gráfico 1: Diagrama de Gantt (barra horizontal apilada con serie invisible)
    # -----------------------------------------------------------------------
    gantt_chart = BarChart()
    gantt_chart.type = "bar"
    gantt_chart.style = 10
    gantt_chart.grouping = "stacked"
    gantt_chart.overlap = 100
    gantt_chart.title = "Diagrama de Gantt (meses)"
    gantt_chart.x_axis.title = "Capítulos"
    gantt_chart.y_axis.title = "Meses"
    gantt_chart.y_axis.scaling.min = 0
    gantt_chart.y_axis.scaling.max = meses
    gantt_chart.x_axis.scaling.orientation = "maxMin"
    gantt_chart.legend = None
    gantt_chart.width = 18
    gantt_chart.height = max(9, 1.1 * len(programados) + 3)

    cats_gantt = Reference(ws, min_col=3, min_row=fila_primera_cap, max_row=fila_ultima_cap)
    data_offset = Reference(ws, min_col=col_offset_gantt, min_row=fila_cab, max_row=fila_ultima_cap)
    data_dur = Reference(ws, min_col=6, min_row=fila_cab, max_row=fila_ultima_cap)

    gantt_chart.add_data(data_offset, titles_from_data=True)
    gantt_chart.add_data(data_dur, titles_from_data=True)
    gantt_chart.set_categories(cats_gantt)

    # Hacer invisible la primera serie (Mes Inicio - 1)
    gantt_chart.series[0].graphicalProperties.noFill = True
    gantt_chart.series[0].graphicalProperties.line.noFill = True
    gantt_chart.series[1].graphicalProperties.solidFill = "2B5B84"

    fila_graficos = fila_acum_pct + 2
    ws.add_chart(gantt_chart, f"A{fila_graficos}")

    # -----------------------------------------------------------------------
    # Gráfico 2: Curva S (Inversión Acumulada %)
    # -----------------------------------------------------------------------
    curva_chart = LineChart()
    curva_chart.title = "Curva S — Inversión Acumulada (%)"
    curva_chart.style = 10
    curva_chart.y_axis.title = "Porcentaje acumulado"
    curva_chart.y_axis.scaling.min = 0
    curva_chart.y_axis.scaling.max = 1.05
    curva_chart.x_axis.title = "Mes"
    curva_chart.width = 18
    curva_chart.height = max(9, 1.1 * len(programados) + 3)

    data_curva = Reference(
        ws,
        min_col=col_ini_mes,
        max_col=col_fin_mes,
        min_row=fila_acum_pct,
        max_row=fila_acum_pct,
    )
    cats_meses = Reference(ws, min_col=col_ini_mes, max_col=col_fin_mes, min_row=fila_cab, max_row=fila_cab)
    curva_chart.add_data(data_curva, from_rows=True, titles_from_data=False)
    curva_chart.set_categories(cats_meses)
    curva_chart.series[0].graphicalProperties.line.solidFill = "DC2626"
    curva_chart.series[0].graphicalProperties.line.width = 28000
    curva_chart.legend = None

    ws.add_chart(curva_chart, f"G{fila_graficos}")

    ws.freeze_panes = f"D{fila_primera_cap}"
    wb.save(ruta_xlsx)


# ---------------------------------------------------------------------------
# Generación de Word (salidas/anejo_plan_obra.docx)
# ---------------------------------------------------------------------------


def _aplicar_bordes_tabla(tabla) -> None:
    tbl_pr = tabla._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{COLOR_BORDE}"/>'
        f'<w:left w:val="single" w:sz="6" w:space="0" w:color="{COLOR_BORDE}"/>'
        f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="{COLOR_BORDE}"/>'
        f'<w:right w:val="single" w:sz="6" w:space="0" w:color="{COLOR_BORDE}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{COLOR_BORDE}"/>'
        f'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="{COLOR_BORDE}"/>'
        "</w:tblBorders>"
    )
    tbl_pr.append(borders)


def _sombrear_celda(celda, color_hex: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
    celda._tc.get_or_add_tcPr().append(shading)


def _escribir_celda(
    celda,
    texto: str,
    negrita: bool = False,
    alineacion: WD_ALIGN_PARAGRAPH = WD_ALIGN_PARAGRAPH.LEFT,
    tam_pt: float = 9.5,
) -> None:
    celda.text = ""
    celda.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p = celda.paragraphs[0]
    p.alignment = alineacion
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run(texto)
    run.font.name = "Arial"
    run.font.size = Pt(tam_pt)
    run.font.bold = negrita
    run.font.color.rgb = COLOR_NEGRO


def _anadir_titulo(doc: Document, texto: str, nivel: int = 1) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12 if nivel == 1 else 8)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(texto)
    run.font.name = "Arial"
    run.font.size = Pt(13 if nivel == 1 else 11.5)
    run.font.bold = True
    run.font.color.rgb = COLOR_NEGRO


def _anadir_parrafo(doc: Document, texto: str, negrita: bool = False) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.line_spacing = 1.15
    run = p.add_run(texto)
    run.font.name = "Arial"
    run.font.size = Pt(11)
    run.font.bold = negrita
    run.font.color.rgb = COLOR_NEGRO


def generar_docx(
    programados: Sequence[CapituloProgramado],
    totales_mes: Sequence[float],
    pct_mes: Sequence[float],
    acum_eur: Sequence[float],
    acum_pct: Sequence[float],
    meses: int,
    titulo_obra: str,
    nombre_bc3: str,
    ruta_gantt_png: Path,
    ruta_curva_png: Path,
    ruta_docx: Path,
) -> None:
    """Genera el Anejo de Plan de Obra en formato Word (.docx)."""
    doc = Document()

    # Configurar márgenes estándar (2,0 cm)
    for sec in doc.sections:
        sec.top_margin = Cm(2.0)
        sec.bottom_margin = Cm(2.0)
        sec.left_margin = Cm(2.0)
        sec.right_margin = Cm(2.0)

    estilo_normal = doc.styles["Normal"]
    estilo_normal.font.name = "Arial"
    estilo_normal.font.size = Pt(11)
    estilo_normal.font.color.rgb = COLOR_NEGRO

    total_pem = sum(c.importe_pem for c in programados)

    # Portada / Cabecera del Anejo
    p_tit = doc.add_paragraph()
    p_tit.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_tit.paragraph_format.space_before = Pt(4)
    p_tit.paragraph_format.space_after = Pt(10)
    r_tit = p_tit.add_run("ANEJO DE PLAN DE OBRA (PROGRAMA DE TRABAJOS)")
    r_tit.font.name = "Arial"
    r_tit.font.size = Pt(15)
    r_tit.font.bold = True
    r_tit.font.color.rgb = COLOR_NEGRO

    _anadir_parrafo(doc, f"Proyecto / Obra: {titulo_obra}", negrita=True)
    _anadir_parrafo(
        doc,
        f"Archivo BC3 de origen: {nombre_bc3} | Presupuesto de Ejecución Material (PEM): "
        f"{formatear_euros(total_pem)} | Plazo total previsto: {meses} meses.",
    )

    # 1. Objeto
    _anadir_titulo(doc, "1. Objeto")
    _anadir_parrafo(
        doc,
        f"El presente Anejo tiene por objeto definir el Programa de Trabajos (Plan de Obra) "
        f"para la ejecución de la obra «{titulo_obra}», estableciendo la secuencia temporal de los "
        f"{len(programados)} capítulos del presupuesto y la previsión de certificaciones mensuales y "
        f"acumuladas a lo largo de un plazo total de {meses} meses.",
    )

    # 2. Criterios de programación y solapamientos
    _anadir_titulo(doc, "2. Criterios de programación y solapamientos aplicados")
    _anadir_parrafo(
        doc,
        "La programación se ha elaborado respetando estrictamente el orden original de capítulos "
        "recogido en el presupuesto BC3, aplicando criterios constructivos habituales en obra civil:",
    )
    criterios = [
        "• Partidas iniciales al arranque: los trabajos previos, replanteos y movimientos de tierras iniciales comienzan en el mes 1.",
        "• Solapamiento por tramos: las unidades de relleno, compactación, reposición o pavimentación se solapan parcialmente con la ejecución de conducciones o zanjas a medida que avanzan los frentes de trabajo.",
        "• Capítulos transversales: Seguridad y Salud, Gestión de Residuos y control de calidad acompañan de forma continua toda o prácticamente toda la duración de la obra.",
        "• Fase final de cierre: pruebas hidráulicas, limpieza, remates y acabados se sitúan en el tramo final hasta la conclusión del plazo.",
        "• Equilibrio económico: la duración de cada capítulo se pondera en función de su peso económico (PEM) para evitar meses vacíos o puntas de certificación desproporcionadas.",
    ]
    for crit in criterios:
        _anadir_parrafo(doc, crit)

    # 3. Tabla resumen de capítulos
    _anadir_titulo(doc, "3. Resumen de capítulos y programación temporal")
    tabla_res = doc.add_table(rows=len(programados) + 2, cols=8)
    tabla_res.alignment = WD_TABLE_ALIGNMENT.CENTER
    _aplicar_bordes_tabla(tabla_res)

    cabs_res = [
        ("Ord.", WD_ALIGN_PARAGRAPH.CENTER),
        ("Código", WD_ALIGN_PARAGRAPH.CENTER),
        ("Capítulo", WD_ALIGN_PARAGRAPH.CENTER),
        ("PEM (€)", WD_ALIGN_PARAGRAPH.CENTER),
        ("% PEM", WD_ALIGN_PARAGRAPH.CENTER),
        ("Inicio", WD_ALIGN_PARAGRAPH.CENTER),
        ("Dur. (m)", WD_ALIGN_PARAGRAPH.CENTER),
        ("Criterio / Solapamiento", WD_ALIGN_PARAGRAPH.CENTER),
    ]
    for c_idx, (txt, ali) in enumerate(cabs_res):
        cel = tabla_res.cell(0, c_idx)
        _sombrear_celda(cel, COLOR_FONDO_CABECERA)
        _escribir_celda(cel, txt, negrita=True, alineacion=ali, tam_pt=9.0)

    for r_idx, cap in enumerate(programados, start=1):
        pct_cap = (cap.importe_pem / total_pem * 100.0) if total_pem > 0 else 0.0
        fila_datos = [
            (str(cap.orden), WD_ALIGN_PARAGRAPH.CENTER),
            (cap.codigo, WD_ALIGN_PARAGRAPH.CENTER),
            (cap.nombre, WD_ALIGN_PARAGRAPH.LEFT),
            (formatear_euros(cap.importe_pem), WD_ALIGN_PARAGRAPH.RIGHT),
            (formatear_porcentaje(pct_cap), WD_ALIGN_PARAGRAPH.RIGHT),
            (f"Mes {cap.mes_inicio}", WD_ALIGN_PARAGRAPH.CENTER),
            (str(cap.duracion), WD_ALIGN_PARAGRAPH.CENTER),
            (cap.nota_solapamiento, WD_ALIGN_PARAGRAPH.LEFT),
        ]
        for c_idx, (txt, ali) in enumerate(fila_datos):
            _escribir_celda(tabla_res.cell(r_idx, c_idx), txt, alineacion=ali, tam_pt=8.8)

    fila_tot = len(programados) + 1
    totales_res = [
        ("", WD_ALIGN_PARAGRAPH.CENTER),
        ("", WD_ALIGN_PARAGRAPH.CENTER),
        ("TOTAL PRESUPUESTO EJECUCIÓN MATERIAL (PEM)", WD_ALIGN_PARAGRAPH.LEFT),
        (formatear_euros(total_pem), WD_ALIGN_PARAGRAPH.RIGHT),
        ("100,00 %", WD_ALIGN_PARAGRAPH.RIGHT),
        ("Mes 1", WD_ALIGN_PARAGRAPH.CENTER),
        (str(meses), WD_ALIGN_PARAGRAPH.CENTER),
        (f"Plazo total: {meses} meses", WD_ALIGN_PARAGRAPH.LEFT),
    ]
    for c_idx, (txt, ali) in enumerate(totales_res):
        cel = tabla_res.cell(fila_tot, c_idx)
        _sombrear_celda(cel, COLOR_FONDO_TOTAL)
        _escribir_celda(cel, txt, negrita=True, alineacion=ali, tam_pt=9.0)

    # 4. Tabla de certificaciones mensuales y acumuladas
    _anadir_titulo(doc, "4. Previsión de certificaciones mensuales y acumuladas")
    tabla_cert = doc.add_table(rows=meses + 2, cols=5)
    tabla_cert.alignment = WD_TABLE_ALIGNMENT.CENTER
    _aplicar_bordes_tabla(tabla_cert)

    cabs_cert = [
        ("Mes", WD_ALIGN_PARAGRAPH.CENTER),
        ("Inversión Mensual (€)", WD_ALIGN_PARAGRAPH.CENTER),
        ("Inversión Mensual (%)", WD_ALIGN_PARAGRAPH.CENTER),
        ("Inversión Acumulada (€)", WD_ALIGN_PARAGRAPH.CENTER),
        ("Inversión Acumulada (%)", WD_ALIGN_PARAGRAPH.CENTER),
    ]
    for c_idx, (txt, ali) in enumerate(cabs_cert):
        cel = tabla_cert.cell(0, c_idx)
        _sombrear_celda(cel, COLOR_FONDO_CABECERA)
        _escribir_celda(cel, txt, negrita=True, alineacion=ali, tam_pt=9.0)

    for m in range(meses):
        r_idx = m + 1
        vals = [
            (f"Mes {m + 1}", WD_ALIGN_PARAGRAPH.CENTER),
            (formatear_euros(totales_mes[m]), WD_ALIGN_PARAGRAPH.RIGHT),
            (formatear_porcentaje(pct_mes[m]), WD_ALIGN_PARAGRAPH.RIGHT),
            (formatear_euros(acum_eur[m]), WD_ALIGN_PARAGRAPH.RIGHT),
            (formatear_porcentaje(acum_pct[m]), WD_ALIGN_PARAGRAPH.RIGHT),
        ]
        for c_idx, (txt, ali) in enumerate(vals):
            _escribir_celda(tabla_cert.cell(r_idx, c_idx), txt, alineacion=ali, tam_pt=9.0)

    r_tot_c = meses + 1
    vals_tot_c = [
        ("TOTAL", WD_ALIGN_PARAGRAPH.CENTER),
        (formatear_euros(sum(totales_mes)), WD_ALIGN_PARAGRAPH.RIGHT),
        ("100,00 %", WD_ALIGN_PARAGRAPH.RIGHT),
        (formatear_euros(acum_eur[-1] if acum_eur else 0.0), WD_ALIGN_PARAGRAPH.RIGHT),
        (formatear_porcentaje(acum_pct[-1] if acum_pct else 0.0), WD_ALIGN_PARAGRAPH.RIGHT),
    ]
    for c_idx, (txt, ali) in enumerate(vals_tot_c):
        cel = tabla_cert.cell(r_tot_c, c_idx)
        _sombrear_celda(cel, COLOR_FONDO_TOTAL)
        _escribir_celda(cel, txt, negrita=True, alineacion=ali, tam_pt=9.0)

    # 5. Gráficos
    _anadir_titulo(doc, "5. Diagrama de Gantt")
    p_img1 = doc.add_paragraph()
    p_img1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img1.add_run().add_picture(str(ruta_gantt_png), width=Cm(16.5))

    _anadir_titulo(doc, "6. Curva S de inversión acumulada")
    p_img2 = doc.add_paragraph()
    p_img2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img2.add_run().add_picture(str(ruta_curva_png), width=Cm(16.5))

    doc.save(ruta_docx)


# ---------------------------------------------------------------------------
# Entrada CLI y flujo principal
# ---------------------------------------------------------------------------


def buscar_primer_bc3(carpeta_entrada: Path) -> Optional[Path]:
    """Devuelve el primer archivo .bc3 encontrado en entrada/ o None si no hay."""
    if not carpeta_entrada.exists() or not carpeta_entrada.is_dir():
        return None
    candidatos = sorted(
        p for p in carpeta_entrada.iterdir() if p.is_file() and p.suffix.lower() == ".bc3"
    )
    return candidatos[0] if candidatos else None


def solicitar_meses_interactivo() -> int:
    """Solicita al usuario en consola el plazo total en meses."""
    while True:
        entrada = input("Introduce el plazo total de la obra en meses (entero >= 1): ").strip()
        try:
            valor = int(entrada)
            if valor >= 1:
                return valor
        except ValueError:
            pass
        print("Valor no válido. Debe ser un número entero mayor o igual que 1.")


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = argparse.ArgumentParser(
        description="Genera el Anejo de Plan de Obra (Excel, PNGs y Word) a partir de un presupuesto BC3."
    )
    parser.add_argument(
        "bc3",
        nargs="?",
        default=None,
        help="Ruta al archivo .bc3. Si se omite, se busca el primer .bc3 en entrada/.",
    )
    parser.add_argument(
        "--meses",
        type=int,
        default=None,
        help="Plazo total de la obra en meses. Si se omite, se pregunta por consola.",
    )
    args = parser.parse_args(argv)

    raiz_repo = Path(__file__).resolve().parent.parent
    carpeta_entrada = raiz_repo / "entrada"
    carpeta_salidas = raiz_repo / "salidas" / "plan de obra"

    if args.bc3:
        ruta_bc3 = Path(args.bc3)
        if not ruta_bc3.is_absolute():
            ruta_bc3 = Path.cwd() / ruta_bc3
        if not ruta_bc3.exists():
            print(f"Aviso: No se encontró el archivo BC3 indicado: {ruta_bc3}")
            return 0
    else:
        ruta_bc3 = buscar_primer_bc3(carpeta_entrada)
        if ruta_bc3 is None:
            print(
                f"Aviso: No se encontró ningún archivo .bc3 en '{carpeta_entrada}'. "
                "Coloca un archivo .bc3 en entrada/ o indica su ruta como argumento."
            )
            return 0

    if args.meses is not None:
        if args.meses < 1:
            print("Error: --meses debe ser un número entero mayor o igual que 1.")
            return 1
        meses = args.meses
    else:
        meses = solicitar_meses_interactivo()

    titulo_obra, capitulos, codificacion = parsear_bc3(ruta_bc3)
    if not capitulos:
        print(f"Aviso: El archivo '{ruta_bc3}' no contiene capítulos válidos.")
        return 0

    programados = programar_capitulos(capitulos, meses)
    _, totales_mes, pct_mes, acum_eur, acum_pct = calcular_matriz_mensual(programados, meses)

    os.makedirs(carpeta_salidas, exist_ok=True)
    ruta_xlsx = carpeta_salidas / "plan_de_obra.xlsx"
    ruta_gantt_png = carpeta_salidas / "gantt_plan_obra.png"
    ruta_curva_png = carpeta_salidas / "curva_s_plan_obra.png"
    ruta_docx = carpeta_salidas / "anejo_plan_obra.docx"

    generar_excel(programados, meses, titulo_obra, ruta_xlsx)
    generar_png_gantt(programados, meses, titulo_obra, ruta_gantt_png)
    generar_png_curva_s(totales_mes, acum_pct, meses, titulo_obra, ruta_curva_png)
    generar_docx(
        programados,
        totales_mes,
        pct_mes,
        acum_eur,
        acum_pct,
        meses,
        titulo_obra,
        ruta_bc3.name,
        ruta_gantt_png,
        ruta_curva_png,
        ruta_docx,
    )

    total_pem = sum(c.importe_pem for c in programados)
    print(f"BC3 leído ({codificacion}): {ruta_bc3}")
    print(f"Obra: {titulo_obra} | Capítulos: {len(programados)} | PEM: {formatear_euros(total_pem)} | Plazo: {meses} meses")
    print(f"Generado Excel: {ruta_xlsx}")
    print(f"Generado Gantt PNG: {ruta_gantt_png}")
    print(f"Generado Curva S PNG: {ruta_curva_png}")
    print(f"Generado Word: {ruta_docx}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
