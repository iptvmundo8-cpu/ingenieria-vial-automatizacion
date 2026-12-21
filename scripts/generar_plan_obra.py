#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Generador automático del Anejo de Plan de Obra (Programa de Trabajos) a partir de un archivo BC3 (FIEBDC-3).

Entradas:
  - Ruta al archivo ``.bc3`` por línea de comandos (opcional). Si no se indica,
    busca automáticamente el primer ``.bc3`` en ``entrada/``.
  - Plazo total de la obra en meses (``--meses``, o solicitado por consola).

Salidas en ``salidas/plan de obra/``:
  - ``plan_de_obra.xlsx``: libro Excel con tabla editable, fórmulas vivas,
    matriz de inversión mensual, acumulados (€ y %), desglose económico
    (GG, BI, Base, IGIC y Presupuesto), diagrama de Gantt y Curva S.
  - ``Cronograma_Programa_de_Trabajos.xlsx``: libro Excel con tabla tipo
    cronograma semanal (4 semanas/mes), fórmulas vivas por semana y resumen
    mensual de PEM, GG, BI, Base, IGIC y Presupuesto, más hoja "Notas".
  - ``gantt_plan_obra.png``: diagrama de Gantt en alta resolución (300 DPI).
  - ``curva_s_plan_obra.png``: gráfico combinado de inversión mensual y Curva S (300 DPI).
  - ``anejo_plan_obra.docx``: documento Word (Arial 11 pt, negro) con objeto,
    criterios de programación, resumen económico, tablas resumen/certificaciones y gráficos.
"""

from __future__ import annotations

import argparse
import json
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
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


COLOR_NEGRO = RGBColor(0x00, 0x00, 0x00)
COLOR_FONDO_CABECERA = "E6E6E6"
COLOR_FONDO_TOTAL = "F2F2F2"
COLOR_BORDE = "000000"


SEMANAS_POR_MES = 4
GG_DEFECTO = 13.0
BI_DEFECTO = 6.0
IGIC_DEFECTO = 7.0


@dataclass
class ParametrosEconomicos:
    """Porcentajes económicos configurables aplicados al presupuesto."""

    gg_pct: float = GG_DEFECTO
    bi_pct: float = BI_DEFECTO
    igic_pct: float = IGIC_DEFECTO

    def calcular_resumen(self, pem: float) -> Tuple[float, float, float, float, float, float]:
        """Devuelve (PEM, GG, BI, Base, IGIC, Presupuesto) para un importe PEM dado."""
        gg = pem * (self.gg_pct / 100.0)
        bi = pem * (self.bi_pct / 100.0)
        base = pem + gg + bi
        igic = base * (self.igic_pct / 100.0)
        presupuesto = base + igic
        return pem, gg, bi, base, igic, presupuesto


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


def formatear_pct_etiqueta(valor: float) -> str:
    """Formatea un porcentaje para etiquetas (13.0 -> '13', 13.5 -> '13,5')."""
    if float(valor).is_integer():
        return str(int(round(valor)))
    txt = f"{valor:.2f}".rstrip("0").rstrip(".")
    return txt.replace(".", ",")


def cargar_parametros_entrada(
    carpeta_entrada: Path,
) -> Tuple[Optional[float], Optional[float], Optional[float], Optional[str]]:
    """Lee parámetros opcionales (gg, bi, igic, cuadrilla) si existen en entrada/.

    Archivos opcionales soportados en ``entrada/``:
      - ``parametros.json`` (claves opcionales: ``gg``, ``bi``, ``igic``,
        ``cuadrilla`` o ``cuadrilla_referencia``).
      - ``cuadrilla.txt`` (texto libre con la cuadrilla de referencia).
    """
    gg: Optional[float] = None
    bi: Optional[float] = None
    igic: Optional[float] = None
    cuadrilla: Optional[str] = None

    if not carpeta_entrada.exists() or not carpeta_entrada.is_dir():
        return gg, bi, igic, cuadrilla

    ruta_json = carpeta_entrada / "parametros.json"
    if ruta_json.exists() and ruta_json.is_file():
        try:
            datos = json.loads(ruta_json.read_text(encoding="utf-8"))
            if isinstance(datos, dict):
                for clave, destino in (("gg", "gg"), ("bi", "bi"), ("igic", "igic")):
                    if clave in datos and datos[clave] is not None:
                        val = float(str(datos[clave]).replace(",", "."))
                        if destino == "gg":
                            gg = val
                        elif destino == "bi":
                            bi = val
                        else:
                            igic = val
                cuad_raw = datos.get("cuadrilla") or datos.get("cuadrilla_referencia")
                if isinstance(cuad_raw, str) and cuad_raw.strip():
                    cuadrilla = cuad_raw.strip()
        except (OSError, ValueError, json.JSONDecodeError) as exc:
            print(f"Aviso: No se pudo leer '{ruta_json}': {exc}")

    if cuadrilla is None:
        ruta_cuad = carpeta_entrada / "cuadrilla.txt"
        if ruta_cuad.exists() and ruta_cuad.is_file():
            try:
                texto = " ".join(ruta_cuad.read_text(encoding="utf-8").split()).strip()
                if texto:
                    cuadrilla = texto
            except OSError as exc:
                print(f"Aviso: No se pudo leer '{ruta_cuad}': {exc}")

    return gg, bi, igic, cuadrilla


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
    params: Optional[ParametrosEconomicos] = None,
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
    y1_max = max_barra * 1.30 if max_barra > 0 else 1.0
    y2_max = 116.0
    ax1.set_ylim(0, y1_max)

    ax2 = ax1.twinx()
    ax2.plot(
        x,
        acum_pct,
        color="#DC2626",
        marker="o",
        linewidth=2.4,
        markersize=6,
        label="Inversión acumulada (% - Curva S)",
        zorder=4,
    )
    ax2.set_ylabel("Inversión acumulada (%)", fontsize=9.5, fontweight="bold", color="#B91C1C")
    ax2.tick_params(axis="y", labelcolor="#B91C1C")
    ax2.set_ylim(0, y2_max)
    ax2.yaxis.set_major_formatter(mticker.PercentFormatter(xmax=100))

    # Estimación conservadora de la altura útil del eje en puntos tipográficos
    # para garantizar separación vertical entre etiquetas de importe (€) y porcentaje (%).
    pt_por_fraccion = 270.0

    for b, xi, val, pct in zip(barras, x, totales_mes, acum_pct):
        centro_x = b.get_x() + b.get_width() / 2.0
        f_top = val / y1_max if y1_max > 0 else 0.0
        f_pct = pct / y2_max if y2_max > 0 else 0.0
        y_top_pt = f_top * pt_por_fraccion
        y_dot_pt = f_pct * pt_por_fraccion

        texto_eur = f"{val:,.0f} €".replace(",", ".")
        texto_pct = f"{pct:.1f}%".replace(".", ",")

        dy_pct = 11
        va_pct = "bottom"

        if val >= max_barra * 0.25:
            # Etiqueta de importe centrada dentro de la barra; si el marcador o su %
            # cae cerca del centro vertical, desplazamos el importe hacia arriba o abajo.
            y_eur = val * 0.50
            y_eur_pt = 0.50 * y_top_pt
            if -20 <= (y_eur_pt - y_dot_pt) <= 32:
                if y_dot_pt >= 0.45 * y_top_pt:
                    y_eur = val * 0.28
                else:
                    y_eur = val * 0.74
                    if abs(0.74 * y_top_pt - y_dot_pt) < 26:
                        dy_pct = -12
                        va_pct = "top"
            ax1.text(
                centro_x,
                y_eur,
                texto_eur,
                ha="center",
                va="center",
                fontsize=7.8,
                fontweight="bold",
                color="white",
                zorder=3,
            )
        else:
            # Etiqueta de importe sobre la barra, evitando solaparse con el % de la Curva S.
            dy_eur = 8.0
            # Comprobar si la etiqueta de % (arriba del punto) invade la franja [y_top+8, y_top+21]
            pct_bot = y_dot_pt + dy_pct
            pct_top = pct_bot + 13.0
            eur_bot = y_top_pt + dy_eur
            eur_top = eur_bot + 13.0
            se_solapan = not (pct_top + 6.0 <= eur_bot or eur_top + 6.0 <= pct_bot)

            if se_solapan:
                if y_dot_pt >= 28.0:
                    # Hay margen suficiente bajo el marcador: colocar % debajo del punto
                    dy_pct = -12
                    va_pct = "top"
                else:
                    # Punto muy próximo al eje X: elevar el importe para dejar aire sobre el %
                    dy_eur = max(dy_eur, (pct_top - y_top_pt) + 10.0)

            ax1.annotate(
                texto_eur,
                xy=(centro_x, val),
                xytext=(0, dy_eur),
                textcoords="offset points",
                ha="center",
                va="bottom",
                fontsize=7.6,
                fontweight="bold",
                color="#1E3A8A",
                zorder=5,
            )

        ax2.annotate(
            texto_pct,
            xy=(xi, pct),
            xytext=(0, dy_pct),
            textcoords="offset points",
            ha="center",
            va=va_pct,
            fontsize=7.8,
            fontweight="bold",
            color="#991B1B",
            bbox=dict(boxstyle="round,pad=0.18", facecolor="white", edgecolor="none", alpha=0.92),
            zorder=6,
        )

    if params is not None:
        total_pem = sum(totales_mes)
        _, _, _, _, _, presupuesto_total = params.calcular_resumen(total_pem)
        gg_lbl = formatear_pct_etiqueta(params.gg_pct)
        bi_lbl = formatear_pct_etiqueta(params.bi_pct)
        igic_lbl = formatear_pct_etiqueta(params.igic_pct)
        subtitulo = (
            f"PEM: {formatear_euros(total_pem)}  |  "
            f"Presupuesto (incl. {gg_lbl}% GG, {bi_lbl}% BI, {igic_lbl}% IGIC): "
            f"{formatear_euros(presupuesto_total)}"
        )
        ax1.set_title(
            f"Curva S e Inversión Mensual — {titulo_obra}\n{subtitulo}",
            fontsize=10.5,
            fontweight="bold",
            pad=12,
        )
    else:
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
    params: ParametrosEconomicos,
) -> None:
    """Genera salidas/plan de obra/plan_de_obra.xlsx con tabla editable, fórmulas vivas y gráficos."""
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
    relleno_pres = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    relleno_edit = PatternFill(start_color="FFF9DB", end_color="FFF9DB", fill_type="solid")

    borde_fino = Border(
        left=Side(style="thin", color="000000"),
        right=Side(style="thin", color="000000"),
        top=Side(style="thin", color="000000"),
        bottom=Side(style="thin", color="000000"),
    )

    gg_lbl = formatear_pct_etiqueta(params.gg_pct)
    bi_lbl = formatear_pct_etiqueta(params.bi_pct)
    igic_lbl = formatear_pct_etiqueta(params.igic_pct)

    ws["A1"] = f"PLAN DE OBRA (PROGRAMA DE TRABAJOS) — {titulo_obra}"
    ws["A1"].font = fuente_titulo
    ws["A2"] = (
        f"Plazo total: {meses} meses | Celdas en amarillo/azul son editables: "
        "al modificar Importe PEM, Mes Inicio, Duración o porcentajes (GG/BI/IGIC) "
        "se recalculan matriz, acumulados, desglose económico y gráficos."
    )
    ws["A2"].font = fuente_sub

    # Fila 3: parámetros económicos editables
    col_ini_mes = 8  # Columna H = Mes 1
    col_fin_mes = col_ini_mes + meses - 1
    col_offset_gantt = col_fin_mes + 1  # Columna auxiliar para gráfico Gantt vivo (=MesInicio-1)

    pares_param = [
        (1, "GG (%)", 2, params.gg_pct / 100.0),
        (3, "BI (%)", 4, params.bi_pct / 100.0),
        (5, "IGIC (%)", 6, params.igic_pct / 100.0),
    ]
    for c_lbl, txt_lbl, c_val, val_num in pares_param:
        cel_l = ws.cell(row=3, column=c_lbl, value=txt_lbl)
        cel_l.font = fuente_cab
        cel_l.fill = relleno_cab
        cel_l.border = borde_fino
        cel_l.alignment = Alignment(horizontal="center", vertical="center")

        cel_v = ws.cell(row=3, column=c_val, value=val_num)
        cel_v.font = fuente_editable
        cel_v.fill = relleno_edit
        cel_v.border = borde_fino
        cel_v.number_format = "0.00%"
        cel_v.alignment = Alignment(horizontal="right", vertical="center")

    ws.merge_cells(start_row=3, start_column=7, end_row=3, end_column=col_fin_mes)
    cel_nota_p = ws.cell(
        row=3,
        column=7,
        value="Porcentajes editables: Gastos Generales (GG), Beneficio Industrial (BI) e IGIC sobre Base (PEM + GG + BI).",
    )
    cel_nota_p.font = Font(name="Arial", size=9, italic=True, color="333333")
    cel_nota_p.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[3].height = 20

    fila_cab = 4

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

    # Filas de totales, acumulados y desglose económico (con fórmulas vivas)
    fila_total_mes = fila_ultima_cap + 1
    fila_pct_mes = fila_ultima_cap + 2
    fila_acum_eur = fila_ultima_cap + 3
    fila_acum_pct = fila_ultima_cap + 4
    fila_gg = fila_ultima_cap + 5
    fila_bi = fila_ultima_cap + 6
    fila_base = fila_ultima_cap + 7
    fila_igic = fila_ultima_cap + 8
    fila_presupuesto = fila_ultima_cap + 9

    etiquetas_resumen = [
        (fila_total_mes, "PEM MENSUAL (€)", "#,##0.00 €", relleno_total),
        (fila_pct_mes, "PORCENTAJE MENSUAL (%)", "0.00%", relleno_total),
        (fila_acum_eur, "TOTAL PEM ACUMULADO (€)", "#,##0.00 €", relleno_total),
        (fila_acum_pct, "PORCENTAJE ACUMULADO (%)", "0.00%", relleno_total),
        (fila_gg, f"{gg_lbl}% GASTOS GENERALES (€)", "#,##0.00 €", relleno_total),
        (fila_bi, f"{bi_lbl}% BENEFICIO INDUSTRIAL (€)", "#,##0.00 €", relleno_total),
        (fila_base, "BASE (€)", "#,##0.00 €", relleno_total),
        (fila_igic, f"{igic_lbl}% IGIC (€)", "#,##0.00 €", relleno_total),
        (fila_presupuesto, "PRESUPUESTO (€)", "#,##0.00 €", relleno_pres),
    ]

    # Formulas de resumen total en columna D
    formulas_col_d = {
        fila_total_mes: f"=SUM(D{fila_primera_cap}:D{fila_ultima_cap})",
        fila_acum_eur: f"=D{fila_total_mes}",
        fila_gg: f"=D{fila_total_mes}*$B$3",
        fila_bi: f"=D{fila_total_mes}*$D$3",
        fila_base: f"=D{fila_total_mes}+D{fila_gg}+D{fila_bi}",
        fila_igic: f"=D{fila_base}*$F$3",
        fila_presupuesto: f"=D{fila_base}+D{fila_igic}",
    }

    for r_res, titulo_res, fmt_res, relleno_res in etiquetas_resumen:
        ws.merge_cells(start_row=r_res, start_column=1, end_row=r_res, end_column=3)
        for c_i in range(1, col_fin_mes + 1):
            ws.cell(row=r_res, column=c_i).border = borde_fino
            ws.cell(row=r_res, column=c_i).fill = relleno_res
            ws.cell(row=r_res, column=c_i).font = fuente_total
        c_lbl = ws.cell(row=r_res, column=1, value=titulo_res)
        c_lbl.alignment = Alignment(horizontal="left", vertical="center")

        if r_res in formulas_col_d:
            c_tot_d = ws.cell(row=r_res, column=4, value=formulas_col_d[r_res])
            c_tot_d.number_format = fmt_res
            c_tot_d.alignment = Alignment(horizontal="right", vertical="center")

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
            elif r_res == fila_acum_pct:
                formula = f"=IF($D${fila_total_mes}>0,{col_let}{fila_acum_eur}/$D${fila_total_mes},0)"
            elif r_res == fila_gg:
                formula = f"={col_let}{fila_acum_eur}*$B$3"
            elif r_res == fila_bi:
                formula = f"={col_let}{fila_acum_eur}*$D$3"
            elif r_res == fila_base:
                formula = f"={col_let}{fila_acum_eur}+{col_let}{fila_gg}+{col_let}{fila_bi}"
            elif r_res == fila_igic:
                formula = f"={col_let}{fila_base}*$F$3"
            else:  # fila_presupuesto
                formula = f"={col_let}{fila_base}+{col_let}{fila_igic}"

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

    fila_graficos = fila_presupuesto + 2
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
# Generación de Excel tipo Cronograma (salidas/plan de obra/Cronograma_Programa_de_Trabajos.xlsx)
# ---------------------------------------------------------------------------


def generar_excel_cronograma(
    programados: Sequence[CapituloProgramado],
    meses: int,
    titulo_obra: str,
    nombre_bc3: str,
    ruta_xlsx: Path,
    params: ParametrosEconomicos,
    cuadrilla_ref: Optional[str] = None,
) -> None:
    """Genera Cronograma_Programa_de_Trabajos.xlsx con hojas 'Cronograma' y 'Notas'."""
    semanas_total = meses * SEMANAS_POR_MES
    gg_lbl = formatear_pct_etiqueta(params.gg_pct)
    bi_lbl = formatear_pct_etiqueta(params.bi_pct)
    igic_lbl = formatear_pct_etiqueta(params.igic_pct)

    wb = Workbook()
    ws = wb.active
    ws.title = "Cronograma"
    ws.views.sheetView[0].showGridLines = True

    # Estilos reutilizables
    fuente_titulo = Font(name="Arial", size=13, bold=True, color="1F2937")
    fuente_param_lbl = Font(name="Arial", size=9.5, bold=True, color="1F2937")
    fuente_editable = Font(name="Arial", size=9.5, bold=False, color="000080")
    fuente_cab_mes = Font(name="Arial", size=9.5, bold=True, color="1F2937")
    fuente_cab_sem = Font(name="Arial", size=9, bold=True, color="1F2937")
    fuente_celda = Font(name="Arial", size=9, color="000000")
    fuente_celda_sem = Font(name="Arial", size=8.5, color="0F172A")
    fuente_total = Font(name="Arial", size=9.5, bold=True, color="000000")
    fuente_nota = Font(name="Arial", size=8.5, italic=True, color="475569")

    relleno_titulo = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
    relleno_cab_main = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    relleno_cab_mes = PatternFill(start_color="CFE2F3", end_color="CFE2F3", fill_type="solid")
    relleno_cab_mes_alt = PatternFill(start_color="E2ECF7", end_color="E2ECF7", fill_type="solid")
    relleno_cab_aux = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    relleno_editable = PatternFill(start_color="FFF9DB", end_color="FFF9DB", fill_type="solid")
    relleno_total = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    relleno_base = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
    relleno_pres = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    relleno_activa = PatternFill(start_color="DCE6F1", end_color="DCE6F1", fill_type="solid")

    lado_fino = Side(style="thin", color="64748B")
    lado_medio = Side(style="medium", color="1E293B")
    borde_fino = Border(left=lado_fino, right=lado_fino, top=lado_fino, bottom=lado_fino)
    borde_cab = Border(left=lado_fino, right=lado_fino, top=lado_medio, bottom=lado_fino)
    borde_total_sup = Border(left=lado_fino, right=lado_fino, top=lado_medio, bottom=lado_fino)
    borde_total_inf = Border(left=lado_fino, right=lado_fino, top=lado_fino, bottom=lado_medio)

    # Coordenadas de columnas
    col_ini_sem = 5  # Columna E = S1
    col_fin_sem = col_ini_sem + semanas_total - 1
    col_cap = col_fin_sem + 1
    col_pem = col_cap + 1
    col_sem = col_pem + 1
    col_eur_sem = col_sem + 1

    let_pem = get_column_letter(col_pem)
    let_sem = get_column_letter(col_sem)
    let_eur_sem = get_column_letter(col_eur_sem)
    let_ini_sem = get_column_letter(col_ini_sem)
    let_fin_sem = get_column_letter(col_fin_sem)

    fmt_euro = "#,##0.00 €"
    fmt_euro_sem = '#,##0.00 €;-#,##0.00 €;""'

    # Fila 1: Título superior dinámico
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=col_eur_sem)
    cel_tit = ws.cell(
        row=1,
        column=1,
        value=(
            f"CRONOGRAMA — PROGRAMA DE TRABAJOS | {titulo_obra} "
            f"(Plazo: {meses} {'mes' if meses == 1 else 'meses'} / {semanas_total} semanas)"
        ),
    )
    cel_tit.font = fuente_titulo
    cel_tit.fill = relleno_titulo
    cel_tit.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for c_i in range(1, col_eur_sem + 1):
        ws.cell(row=1, column=c_i).border = borde_fino
    ws.row_dimensions[1].height = 28

    # Fila 2: Parámetros económicos configurables (GG=$C$2, BI=$E$2, IGIC=$G$2)
    c_pinfo = ws.cell(row=2, column=1, value="Parámetros económicos editables (4 sem./mes):")
    c_pinfo.font = fuente_param_lbl
    c_pinfo.fill = relleno_total
    c_pinfo.border = borde_fino
    c_pinfo.alignment = Alignment(horizontal="left", vertical="center")

    parametros_fila2 = [
        (2, "GG (%)", 3, params.gg_pct / 100.0),
        (4, "BI (%)", 5, params.bi_pct / 100.0),
        (6, "IGIC (%)", 7, params.igic_pct / 100.0),
    ]
    for c_lbl, txt_lbl, c_val, val_num in parametros_fila2:
        cl = ws.cell(row=2, column=c_lbl, value=txt_lbl)
        cl.font = fuente_param_lbl
        cl.fill = relleno_cab_main
        cl.border = borde_fino
        cl.alignment = Alignment(horizontal="center", vertical="center")

        cv = ws.cell(row=2, column=c_val, value=val_num)
        cv.font = fuente_editable
        cv.fill = relleno_editable
        cv.border = borde_fino
        cv.number_format = "0.00%"
        cv.alignment = Alignment(horizontal="right", vertical="center")

    if col_eur_sem >= 8:
        ws.merge_cells(start_row=2, start_column=8, end_row=2, end_column=col_eur_sem)
        cn = ws.cell(
            row=2,
            column=8,
            value=(
                "Celdas en amarillo son editables (Sem. inicio, Sem. fin, PEM, GG, BI e IGIC). "
                "Las semanas activas se calculan y resaltan automáticamente."
            ),
        )
        cn.font = fuente_nota
        cn.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        for c_i in range(8, col_eur_sem + 1):
            ws.cell(row=2, column=c_i).border = borde_fino
    ws.row_dimensions[2].height = 22

    # Filas 3 y 4: Encabezados agrupados por mes y bloque auxiliar
    fila_cab_mes = 3
    fila_cab_sem = 4

    cabs_fijas = [
        (1, "ACTIVIDAD"),
        (2, "Sem. inicio"),
        (3, "Sem. fin"),
        (4, "Duración (sem.)"),
    ]
    for c_idx, txt in cabs_fijas:
        ws.merge_cells(start_row=fila_cab_mes, start_column=c_idx, end_row=fila_cab_sem, end_column=c_idx)
        cel = ws.cell(row=fila_cab_mes, column=c_idx, value=txt)
        cel.font = fuente_cab_mes
        cel.fill = relleno_cab_main
        cel.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.cell(row=fila_cab_mes, column=c_idx).border = borde_cab
        ws.cell(row=fila_cab_sem, column=c_idx).border = borde_fino

    for m in range(1, meses + 1):
        c_ini = col_ini_sem + (m - 1) * SEMANAS_POR_MES
        c_fin = c_ini + SEMANAS_POR_MES - 1
        relleno_m = relleno_cab_mes if m % 2 == 1 else relleno_cab_mes_alt
        ws.merge_cells(start_row=fila_cab_mes, start_column=c_ini, end_row=fila_cab_mes, end_column=c_fin)
        cel_m = ws.cell(row=fila_cab_mes, column=c_ini, value=f"MES {m}")
        cel_m.font = fuente_cab_mes
        cel_m.fill = relleno_m
        cel_m.alignment = Alignment(horizontal="center", vertical="center")
        for c_k in range(c_ini, c_fin + 1):
            ws.cell(row=fila_cab_mes, column=c_k).border = borde_cab
            ws.cell(row=fila_cab_mes, column=c_k).fill = relleno_m

            num_s = c_k - col_ini_sem + 1
            cel_s = ws.cell(row=fila_cab_sem, column=c_k, value=f"S{num_s}")
            cel_s.font = fuente_cab_sem
            cel_s.fill = relleno_m
            cel_s.border = borde_fino
            cel_s.alignment = Alignment(horizontal="center", vertical="center")

    # Cabecera bloque auxiliar
    ws.merge_cells(start_row=fila_cab_mes, start_column=col_cap, end_row=fila_cab_mes, end_column=col_eur_sem)
    cel_aux_tit = ws.cell(row=fila_cab_mes, column=col_cap, value="BLOQUE AUXILIAR (REPARTO)")
    cel_aux_tit.font = fuente_cab_mes
    cel_aux_tit.fill = relleno_cab_aux
    cel_aux_tit.alignment = Alignment(horizontal="center", vertical="center")
    for c_k in range(col_cap, col_eur_sem + 1):
        ws.cell(row=fila_cab_mes, column=c_k).border = borde_cab
        ws.cell(row=fila_cab_mes, column=c_k).fill = relleno_cab_aux

    for c_idx, txt in (
        (col_cap, "CAPITULO"),
        (col_pem, "PEM"),
        (col_sem, "SEMANAS"),
        (col_eur_sem, "€/SEMANA"),
    ):
        cel_a = ws.cell(row=fila_cab_sem, column=c_idx, value=txt)
        cel_a.font = fuente_cab_sem
        cel_a.fill = relleno_cab_aux
        cel_a.border = borde_fino
        cel_a.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws.row_dimensions[fila_cab_mes].height = 22
    ws.row_dimensions[fila_cab_sem].height = 22

    # Filas de actividades
    fila_primera_act = 5
    fila_ultima_act = fila_primera_act + len(programados) - 1

    for idx, cap in enumerate(programados):
        r = fila_primera_act + idx
        sem_inicio = (cap.mes_inicio - 1) * SEMANAS_POR_MES + 1
        sem_fin = (cap.mes_inicio + cap.duracion - 1) * SEMANAS_POR_MES

        c_act = ws.cell(row=r, column=1, value=cap.nombre)
        c_ini = ws.cell(row=r, column=2, value=sem_inicio)
        c_fin = ws.cell(row=r, column=3, value=sem_fin)
        c_dur = ws.cell(row=r, column=4, value=f"=C{r}-B{r}+1")

        c_act.font = fuente_celda
        c_act.border = borde_fino
        c_act.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

        for c_ed in (c_ini, c_fin):
            c_ed.font = fuente_editable
            c_ed.fill = relleno_editable
            c_ed.border = borde_fino
            c_ed.number_format = "0"
            c_ed.alignment = Alignment(horizontal="center", vertical="center")

        c_dur.font = fuente_celda
        c_dur.border = borde_fino
        c_dur.number_format = "0"
        c_dur.alignment = Alignment(horizontal="center", vertical="center")

        # Celdas semanales S1..SN con fórmula viva
        for s in range(1, semanas_total + 1):
            col_s = col_ini_sem + s - 1
            cel_s = ws.cell(
                row=r,
                column=col_s,
                value=f"=IF(AND({s}>=$B{r},{s}<=$C{r}),${let_eur_sem}{r},0)",
            )
            cel_s.font = fuente_celda_sem
            cel_s.border = borde_fino
            cel_s.number_format = fmt_euro_sem
            cel_s.alignment = Alignment(horizontal="right", vertical="center")

        # Bloque auxiliar a la derecha
        c_cap = ws.cell(row=r, column=col_cap, value=cap.codigo)
        c_cap.font = fuente_celda
        c_cap.border = borde_fino
        c_cap.alignment = Alignment(horizontal="center", vertical="center")

        c_pem = ws.cell(row=r, column=col_pem, value=cap.importe_pem)
        c_pem.font = fuente_editable
        c_pem.fill = relleno_editable
        c_pem.border = borde_fino
        c_pem.number_format = fmt_euro
        c_pem.alignment = Alignment(horizontal="right", vertical="center")

        c_sem = ws.cell(row=r, column=col_sem, value=f"=D{r}")
        c_sem.font = fuente_celda
        c_sem.border = borde_fino
        c_sem.number_format = "0"
        c_sem.alignment = Alignment(horizontal="center", vertical="center")

        c_es = ws.cell(
            row=r,
            column=col_eur_sem,
            value=f"=IF({let_sem}{r}>0,{let_pem}{r}/{let_sem}{r},0)",
        )
        c_es.font = fuente_celda
        c_es.border = borde_fino
        c_es.number_format = fmt_euro
        c_es.alignment = Alignment(horizontal="right", vertical="center")

        ws.row_dimensions[r].height = 24 if len(cap.nombre) > 45 else 20

    # Formato condicional para resaltar semanas activas (> 0)
    rango_semanas = f"{let_ini_sem}{fila_primera_act}:{let_fin_sem}{fila_ultima_act}"
    ws.conditional_formatting.add(
        rango_semanas,
        CellIsRule(operator="greaterThan", formula=["0"], fill=relleno_activa),
    )

    # 7 filas de resumen económico con fórmulas reales por mes
    fila_pem_mensual = fila_ultima_act + 1
    fila_pem_acum = fila_ultima_act + 2
    fila_gg = fila_ultima_act + 3
    fila_bi = fila_ultima_act + 4
    fila_base = fila_ultima_act + 5
    fila_igic = fila_ultima_act + 6
    fila_presupuesto = fila_ultima_act + 7

    let_ultimo_mes_ini = get_column_letter(col_ini_sem + (meses - 1) * SEMANAS_POR_MES)

    filas_resumen = [
        (fila_pem_mensual, "PEM MENSUAL", relleno_total, borde_total_sup, "TOTAL PEM", f"=SUM({let_pem}{fila_primera_act}:{let_pem}{fila_ultima_act})"),
        (fila_pem_acum, "TOTAL PEM ACUMULADO", relleno_total, borde_fino, "DIF. CUADRE", f"={let_pem}{fila_pem_mensual}-{let_ultimo_mes_ini}{fila_pem_acum}"),
        (fila_gg, f"{gg_lbl}% GASTOS GENERALES", relleno_total, borde_fino, f"{gg_lbl}% GG", f"={let_pem}{fila_pem_mensual}*$C$2"),
        (fila_bi, f"{bi_lbl}% BENEFICIO INDUSTRIAL", relleno_total, borde_fino, f"{bi_lbl}% BI", f"={let_pem}{fila_pem_mensual}*$E$2"),
        (fila_base, "BASE", relleno_base, borde_fino, "BASE", f"={let_pem}{fila_pem_mensual}+{let_pem}{fila_gg}+{let_pem}{fila_bi}"),
        (fila_igic, f"{igic_lbl}% IGIC", relleno_total, borde_fino, f"{igic_lbl}% IGIC", f"={let_pem}{fila_base}*$G$2"),
        (fila_presupuesto, "PRESUPUESTO", relleno_pres, borde_total_inf, "PRESUPUESTO", f"={let_pem}{fila_base}+{let_pem}{fila_igic}"),
    ]

    for r_res, etiqueta, relleno_r, borde_r, aux_lbl, aux_formula in filas_resumen:
        ws.merge_cells(start_row=r_res, start_column=1, end_row=r_res, end_column=4)
        cel_lbl = ws.cell(row=r_res, column=1, value=etiqueta)
        cel_lbl.font = fuente_total
        cel_lbl.alignment = Alignment(horizontal="left", vertical="center")
        for c_i in range(1, 5):
            ws.cell(row=r_res, column=c_i).fill = relleno_r
            ws.cell(row=r_res, column=c_i).border = borde_r

        for m in range(1, meses + 1):
            c_ini = col_ini_sem + (m - 1) * SEMANAS_POR_MES
            c_fin = c_ini + SEMANAS_POR_MES - 1
            let_m_ini = get_column_letter(c_ini)
            let_m_fin = get_column_letter(c_fin)
            let_m_prev = get_column_letter(c_ini - SEMANAS_POR_MES)

            if r_res == fila_pem_mensual:
                formula = f"=SUM({let_m_ini}{fila_primera_act}:{let_m_fin}{fila_ultima_act})"
            elif r_res == fila_pem_acum:
                if m == 1:
                    formula = f"={let_m_ini}{fila_pem_mensual}"
                else:
                    formula = f"={let_m_prev}{fila_pem_acum}+{let_m_ini}{fila_pem_mensual}"
            elif r_res == fila_gg:
                formula = f"={let_m_ini}{fila_pem_acum}*$C$2"
            elif r_res == fila_bi:
                formula = f"={let_m_ini}{fila_pem_acum}*$E$2"
            elif r_res == fila_base:
                formula = f"={let_m_ini}{fila_pem_acum}+{let_m_ini}{fila_gg}+{let_m_ini}{fila_bi}"
            elif r_res == fila_igic:
                formula = f"={let_m_ini}{fila_base}*$G$2"
            else:  # fila_presupuesto
                formula = f"={let_m_ini}{fila_base}+{let_m_ini}{fila_igic}"

            ws.merge_cells(start_row=r_res, start_column=c_ini, end_row=r_res, end_column=c_fin)
            cel_v = ws.cell(row=r_res, column=c_ini, value=formula)
            cel_v.font = fuente_total
            cel_v.number_format = fmt_euro
            cel_v.alignment = Alignment(horizontal="right", vertical="center")
            for c_k in range(c_ini, c_fin + 1):
                ws.cell(row=r_res, column=c_k).fill = relleno_r
                ws.cell(row=r_res, column=c_k).border = borde_r

        # Bloque de contraste/control en las columnas auxiliares
        cel_al = ws.cell(row=r_res, column=col_cap, value=aux_lbl)
        cel_al.font = fuente_total
        cel_al.fill = relleno_r
        cel_al.border = borde_r
        cel_al.alignment = Alignment(horizontal="center", vertical="center")

        cel_av = ws.cell(row=r_res, column=col_pem, value=aux_formula)
        cel_av.font = fuente_total
        cel_av.fill = relleno_r
        cel_av.border = borde_r
        cel_av.number_format = fmt_euro
        cel_av.alignment = Alignment(horizontal="right", vertical="center")

        ws.merge_cells(start_row=r_res, start_column=col_sem, end_row=r_res, end_column=col_eur_sem)
        for c_k in (col_sem, col_eur_sem):
            ws.cell(row=r_res, column=c_k).fill = relleno_r
            ws.cell(row=r_res, column=c_k).border = borde_r
        if r_res == fila_pem_acum:
            cel_chk = ws.cell(row=r_res, column=col_sem, value="Control: 0,00 € = cuadre exacto")
            cel_chk.font = fuente_nota
            cel_chk.alignment = Alignment(horizontal="center", vertical="center")

        ws.row_dimensions[r_res].height = 22 if r_res == fila_presupuesto else 20

    # Anchos de columna
    ws.column_dimensions["A"].width = 42
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["C"].width = 12
    ws.column_dimensions["D"].width = 15
    for s in range(1, semanas_total + 1):
        ws.column_dimensions[get_column_letter(col_ini_sem + s - 1)].width = 13
    ws.column_dimensions[get_column_letter(col_cap)].width = 15
    ws.column_dimensions[get_column_letter(col_pem)].width = 17
    ws.column_dimensions[get_column_letter(col_sem)].width = 11
    ws.column_dimensions[get_column_letter(col_eur_sem)].width = 15

    ws.freeze_panes = f"E{fila_primera_act}"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A3 if semanas_total > 16 else ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    # -----------------------------------------------------------------------
    # Hoja 2: Notas
    # -----------------------------------------------------------------------
    ws_n = wb.create_sheet(title="Notas")
    ws_n.views.sheetView[0].showGridLines = True

    ws_n.merge_cells("A1:H1")
    ct_n = ws_n.cell(row=1, column=1, value=f"NOTAS Y CRITERIOS DEL CRONOGRAMA — {titulo_obra}")
    ct_n.font = fuente_titulo
    ct_n.fill = relleno_titulo
    ct_n.alignment = Alignment(horizontal="center", vertical="center")
    for c_i in range(1, 9):
        ws_n.cell(row=1, column=c_i).border = borde_fino
    ws_n.row_dimensions[1].height = 28

    # Sección 1: Datos generales y supuestos
    ws_n.merge_cells("A3:H3")
    cs1 = ws_n.cell(row=3, column=1, value="1. Plazo total supuesto, cuadrilla de referencia y parámetros")
    cs1.font = fuente_cab_mes
    cs1.fill = relleno_cab_main
    cs1.alignment = Alignment(horizontal="left", vertical="center")
    for c_i in range(1, 9):
        ws_n.cell(row=3, column=c_i).border = borde_fino
    ws_n.row_dimensions[3].height = 22

    texto_cuadrilla = (
        cuadrilla_ref
        if cuadrilla_ref
        else "No definida en entrada/ (opcional: indicar mediante --cuadrilla, entrada/cuadrilla.txt o entrada/parametros.json)."
    )

    datos_generales = [
        ("Obra / Proyecto", titulo_obra, None),
        ("Archivo BC3 de origen", nombre_bc3, None),
        (
            "Plazo total supuesto",
            f"{meses} {'mes' if meses == 1 else 'meses'} ({semanas_total} semanas, a razón de {SEMANAS_POR_MES} semanas/mes)",
            None,
        ),
        ("Cuadrilla de referencia", texto_cuadrilla, None),
        ("Gastos Generales (GG)", "=Cronograma!$C$2", "0.00%"),
        ("Beneficio Industrial (BI)", "=Cronograma!$E$2", "0.00%"),
        ("IGIC", "=Cronograma!$G$2", "0.00%"),
        (
            "Criterio de reparto semanal",
            "Distribución lineal uniforme en las semanas activas de cada actividad (€/SEMANA = PEM / SEMANAS).",
            None,
        ),
    ]
    for offset, (etq, valor, fmt_v) in enumerate(datos_generales):
        r = 4 + offset
        ws_n.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        ws_n.merge_cells(start_row=r, start_column=3, end_row=r, end_column=8)
        cl = ws_n.cell(row=r, column=1, value=etq)
        cl.font = fuente_total
        cl.fill = relleno_total
        cl.alignment = Alignment(horizontal="left", vertical="center")

        cv = ws_n.cell(row=r, column=3, value=valor)
        cv.font = fuente_celda
        cv.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        if fmt_v:
            cv.number_format = fmt_v
        for c_i in range(1, 9):
            ws_n.cell(row=r, column=c_i).border = borde_fino
        ws_n.row_dimensions[r].height = 20

    # Sección 2: Resumen económico vinculado en vivo con la hoja Cronograma
    r_sec2 = 13
    ws_n.merge_cells(start_row=r_sec2, start_column=1, end_row=r_sec2, end_column=8)
    cs2 = ws_n.cell(row=r_sec2, column=1, value="2. Resumen económico de referencia (vinculado a hoja 'Cronograma')")
    cs2.font = fuente_cab_mes
    cs2.fill = relleno_cab_main
    cs2.alignment = Alignment(horizontal="left", vertical="center")
    for c_i in range(1, 9):
        ws_n.cell(row=r_sec2, column=c_i).border = borde_fino
    ws_n.row_dimensions[r_sec2].height = 22

    resumen_notas = [
        ("TOTAL PEM", f"=Cronograma!{let_pem}{fila_pem_mensual}", relleno_total, False),
        (f"{gg_lbl}% GASTOS GENERALES", f"=Cronograma!{let_pem}{fila_gg}", None, False),
        (f"{bi_lbl}% BENEFICIO INDUSTRIAL", f"=Cronograma!{let_pem}{fila_bi}", None, False),
        ("BASE (PEM + GG + BI)", f"=Cronograma!{let_pem}{fila_base}", relleno_base, True),
        (f"{igic_lbl}% IGIC", f"=Cronograma!{let_pem}{fila_igic}", None, False),
        ("PRESUPUESTO (Base + IGIC)", f"=Cronograma!{let_pem}{fila_presupuesto}", relleno_pres, True),
    ]
    for offset, (etq, formula, rell, negrita) in enumerate(resumen_notas):
        r = r_sec2 + 1 + offset
        ws_n.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        ws_n.merge_cells(start_row=r, start_column=4, end_row=r, end_column=5)
        ws_n.merge_cells(start_row=r, start_column=6, end_row=r, end_column=8)
        cl = ws_n.cell(row=r, column=1, value=etq)
        cl.font = fuente_total if negrita else fuente_celda
        cl.alignment = Alignment(horizontal="left", vertical="center")

        cv = ws_n.cell(row=r, column=4, value=formula)
        cv.font = fuente_total if negrita else fuente_celda
        cv.number_format = fmt_euro
        cv.alignment = Alignment(horizontal="right", vertical="center")
        for c_i in range(1, 9):
            ws_n.cell(row=r, column=c_i).border = borde_fino
            if rell is not None:
                ws_n.cell(row=r, column=c_i).fill = rell
        ws_n.row_dimensions[r].height = 20

    # Sección 3: Secuencia lógica resumida de las actividades
    r_sec3 = r_sec2 + len(resumen_notas) + 2
    ws_n.merge_cells(start_row=r_sec3, start_column=1, end_row=r_sec3, end_column=8)
    cs3 = ws_n.cell(row=r_sec3, column=1, value="3. Secuencia lógica resumida de las actividades de la obra")
    cs3.font = fuente_cab_mes
    cs3.fill = relleno_cab_main
    cs3.alignment = Alignment(horizontal="left", vertical="center")
    for c_i in range(1, 9):
        ws_n.cell(row=r_sec3, column=c_i).border = borde_fino
    ws_n.row_dimensions[r_sec3].height = 22

    r_cab_n = r_sec3 + 1
    encabezados_notas = [
        "Ord.",
        "Capítulo",
        "Actividad",
        "Meses",
        "Semanas",
        "Dur. (sem.)",
        "Tipo",
        "Secuencia / Criterio",
    ]
    for c_i, txt in enumerate(encabezados_notas, start=1):
        cel = ws_n.cell(row=r_cab_n, column=c_i, value=txt)
        cel.font = fuente_cab_sem
        cel.fill = relleno_cab_aux
        cel.border = borde_fino
        cel.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws_n.row_dimensions[r_cab_n].height = 22

    nombres_cat = {
        "inicial": "Arranque / Inicial",
        "ejecucion": "Ejecución principal",
        "solapado": "Solapado por tramos",
        "transversal": "Transversal",
        "final": "Pruebas y remates",
        "unico": "Ejecución única",
    }

    for idx, cap in enumerate(programados):
        r = r_cab_n + 1 + idx
        r_crono = fila_primera_act + idx
        mes_fin = cap.mes_inicio + cap.duracion - 1
        s_ini = (cap.mes_inicio - 1) * SEMANAS_POR_MES + 1
        s_fin = mes_fin * SEMANAS_POR_MES
        vals = [
            (cap.orden, "center", "0"),
            (cap.codigo, "center", None),
            (cap.nombre, "left", None),
            (f"M{cap.mes_inicio}–M{mes_fin}", "center", None),
            (f"S{s_ini}–S{s_fin}", "center", None),
            (f"=Cronograma!D{r_crono}", "center", "0"),
            (nombres_cat.get(cap.categoria, cap.categoria), "center", None),
            (cap.nota_solapamiento, "left", None),
        ]
        for c_i, (val, ali, num_fmt) in enumerate(vals, start=1):
            cel = ws_n.cell(row=r, column=c_i, value=val)
            cel.font = fuente_celda
            cel.border = borde_fino
            cel.alignment = Alignment(horizontal=ali, vertical="center", wrap_text=True)
            if num_fmt:
                cel.number_format = num_fmt
        ws_n.row_dimensions[r].height = 26 if len(cap.nota_solapamiento) > 48 or len(cap.nombre) > 42 else 20

    anchos_notas = {
        1: 7,
        2: 12,
        3: 38,
        4: 11,
        5: 12,
        6: 12,
        7: 20,
        8: 48,
    }
    for c_i, ancho in anchos_notas.items():
        ws_n.column_dimensions[get_column_letter(c_i)].width = ancho

    ws_n.page_setup.orientation = ws_n.ORIENTATION_LANDSCAPE
    ws_n.page_setup.paperSize = ws_n.PAPERSIZE_A4
    ws_n.sheet_properties.pageSetUpPr.fitToPage = True
    ws_n.page_setup.fitToWidth = 1
    ws_n.page_setup.fitToHeight = 0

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
    params: ParametrosEconomicos,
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
    _, total_gg, total_bi, total_base, total_igic, total_presupuesto = params.calcular_resumen(total_pem)
    gg_lbl = formatear_pct_etiqueta(params.gg_pct)
    bi_lbl = formatear_pct_etiqueta(params.bi_pct)
    igic_lbl = formatear_pct_etiqueta(params.igic_pct)
    semanas_total = meses * SEMANAS_POR_MES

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
        f"Archivo BC3 de origen: {nombre_bc3} | PEM: {formatear_euros(total_pem)} | "
        f"Presupuesto ({gg_lbl}% GG, {bi_lbl}% BI, {igic_lbl}% IGIC): {formatear_euros(total_presupuesto)} | "
        f"Plazo total previsto: {meses} meses ({semanas_total} semanas).",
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

    # 4.1. Resumen económico global (GG, BI e IGIC)
    _anadir_titulo(doc, "4.1. Resumen económico del presupuesto", nivel=2)
    tabla_eco_glob = doc.add_table(rows=7, cols=3)
    tabla_eco_glob.alignment = WD_TABLE_ALIGNMENT.CENTER
    _aplicar_bordes_tabla(tabla_eco_glob)
    for c_idx, (txt, ali) in enumerate(
        [
            ("Concepto", WD_ALIGN_PARAGRAPH.CENTER),
            ("Criterio / Porcentaje", WD_ALIGN_PARAGRAPH.CENTER),
            ("Importe (€)", WD_ALIGN_PARAGRAPH.CENTER),
        ]
    ):
        cel = tabla_eco_glob.cell(0, c_idx)
        _sombrear_celda(cel, COLOR_FONDO_CABECERA)
        _escribir_celda(cel, txt, negrita=True, alineacion=ali, tam_pt=9.0)

    filas_eco_glob = [
        ("Presupuesto de Ejecución Material (PEM)", "Suma de capítulos", total_pem, False),
        (f"{gg_lbl}% Gastos Generales", f"{gg_lbl} % sobre PEM", total_gg, False),
        (f"{bi_lbl}% Beneficio Industrial", f"{bi_lbl} % sobre PEM", total_bi, False),
        ("Base (PEM + GG + BI)", "Subtotal antes de IGIC", total_base, True),
        (f"{igic_lbl}% IGIC", f"{igic_lbl} % sobre Base", total_igic, False),
        ("PRESUPUESTO (Base + IGIC)", "Total con impuestos", total_presupuesto, True),
    ]
    for r_i, (concepto, crit, imp, resaltar) in enumerate(filas_eco_glob, start=1):
        for c_idx, (txt, ali) in enumerate(
            [
                (concepto, WD_ALIGN_PARAGRAPH.LEFT),
                (crit, WD_ALIGN_PARAGRAPH.CENTER),
                (formatear_euros(imp), WD_ALIGN_PARAGRAPH.RIGHT),
            ]
        ):
            cel = tabla_eco_glob.cell(r_i, c_idx)
            if resaltar:
                _sombrear_celda(cel, COLOR_FONDO_TOTAL)
            _escribir_celda(cel, txt, negrita=resaltar, alineacion=ali, tam_pt=9.0)

    # 4.2. Desglose económico acumulado mensual (GG, BI e IGIC)
    _anadir_titulo(doc, "4.2. Desglose económico acumulado mensual", nivel=2)
    tabla_desglose = doc.add_table(rows=meses + 1, cols=8)
    tabla_desglose.alignment = WD_TABLE_ALIGNMENT.CENTER
    tabla_desglose.autofit = False
    _aplicar_bordes_tabla(tabla_desglose)

    anchos_desg_cm = [1.0, 2.28, 2.28, 2.28, 2.28, 2.28, 2.28, 2.32]
    for c_idx, ancho_cm in enumerate(anchos_desg_cm):
        tabla_desglose.columns[c_idx].width = Cm(ancho_cm)

    cabs_desg = [
        "Mes",
        "PEM Mensual (€)",
        "Total PEM Acum. (€)",
        f"{gg_lbl}% GG (€)",
        f"{bi_lbl}% BI (€)",
        "Base (€)",
        f"{igic_lbl}% IGIC (€)",
        "Presupuesto (€)",
    ]
    for c_idx, txt in enumerate(cabs_desg):
        cel = tabla_desglose.cell(0, c_idx)
        cel.width = Cm(anchos_desg_cm[c_idx])
        _sombrear_celda(cel, COLOR_FONDO_CABECERA)
        _escribir_celda(cel, txt, negrita=True, alineacion=WD_ALIGN_PARAGRAPH.CENTER, tam_pt=8.0)

    for m in range(meses):
        pem_m = totales_mes[m]
        pem_a, gg_m, bi_m, base_m, igic_m, pres_m = params.calcular_resumen(acum_eur[m])
        fila_d = [
            (f"M{m + 1}", WD_ALIGN_PARAGRAPH.CENTER),
            (formatear_euros(pem_m), WD_ALIGN_PARAGRAPH.RIGHT),
            (formatear_euros(pem_a), WD_ALIGN_PARAGRAPH.RIGHT),
            (formatear_euros(gg_m), WD_ALIGN_PARAGRAPH.RIGHT),
            (formatear_euros(bi_m), WD_ALIGN_PARAGRAPH.RIGHT),
            (formatear_euros(base_m), WD_ALIGN_PARAGRAPH.RIGHT),
            (formatear_euros(igic_m), WD_ALIGN_PARAGRAPH.RIGHT),
            (formatear_euros(pres_m), WD_ALIGN_PARAGRAPH.RIGHT),
        ]
        for c_idx, (txt, ali) in enumerate(fila_d):
            cel = tabla_desglose.cell(m + 1, c_idx)
            cel.width = Cm(anchos_desg_cm[c_idx])
            if m == meses - 1:
                _sombrear_celda(cel, COLOR_FONDO_TOTAL)
            _escribir_celda(cel, txt, negrita=(m == meses - 1), alineacion=ali, tam_pt=7.8)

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
        description=(
            "Genera el Anejo de Plan de Obra (Excel, Cronograma semanal, PNGs y Word) "
            "a partir de un presupuesto BC3, incluyendo GG, BI e IGIC configurables."
        )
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
    parser.add_argument(
        "--gg",
        type=float,
        default=None,
        help=f"Porcentaje de Gastos Generales (por defecto {GG_DEFECTO:.0f}%%).",
    )
    parser.add_argument(
        "--bi",
        type=float,
        default=None,
        help=f"Porcentaje de Beneficio Industrial (por defecto {BI_DEFECTO:.0f}%%).",
    )
    parser.add_argument(
        "--igic",
        type=float,
        default=None,
        help=f"Porcentaje de IGIC sobre Base = PEM + GG + BI (por defecto {IGIC_DEFECTO:.0f}%%).",
    )
    parser.add_argument(
        "--cuadrilla",
        type=str,
        default=None,
        help="Descripción opcional de la cuadrilla de referencia para la hoja 'Notas' del cronograma.",
    )
    parser.add_argument(
        "--salida",
        type=str,
        default=None,
        help="Carpeta de destino para los archivos generados (por defecto: salidas/plan de obra/).",
    )
    args = parser.parse_args(argv)

    raiz_repo = Path(__file__).resolve().parent.parent
    carpeta_entrada = raiz_repo / "entrada"
    if args.salida:
        carpeta_salidas = Path(args.salida)
        if not carpeta_salidas.is_absolute():
            carpeta_salidas = Path.cwd() / carpeta_salidas
    else:
        carpeta_salidas = raiz_repo / "salidas" / "plan de obra"

    gg_ent, bi_ent, igic_ent, cuadrilla_ent = cargar_parametros_entrada(carpeta_entrada)
    gg_pct = args.gg if args.gg is not None else (gg_ent if gg_ent is not None else GG_DEFECTO)
    bi_pct = args.bi if args.bi is not None else (bi_ent if bi_ent is not None else BI_DEFECTO)
    igic_pct = args.igic if args.igic is not None else (igic_ent if igic_ent is not None else IGIC_DEFECTO)
    cuadrilla_ref = args.cuadrilla.strip() if (args.cuadrilla and args.cuadrilla.strip()) else cuadrilla_ent

    if gg_pct < 0 or bi_pct < 0 or igic_pct < 0:
        print("Error: Los porcentajes --gg, --bi e --igic deben ser mayores o iguales que 0.")
        return 1

    params = ParametrosEconomicos(gg_pct=gg_pct, bi_pct=bi_pct, igic_pct=igic_pct)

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
    ruta_cronograma_xlsx = carpeta_salidas / "Cronograma_Programa_de_Trabajos.xlsx"
    ruta_gantt_png = carpeta_salidas / "gantt_plan_obra.png"
    ruta_curva_png = carpeta_salidas / "curva_s_plan_obra.png"
    ruta_docx = carpeta_salidas / "anejo_plan_obra.docx"

    generar_excel(programados, meses, titulo_obra, ruta_xlsx, params)
    generar_excel_cronograma(
        programados,
        meses,
        titulo_obra,
        ruta_bc3.name,
        ruta_cronograma_xlsx,
        params,
        cuadrilla_ref=cuadrilla_ref,
    )
    generar_png_gantt(programados, meses, titulo_obra, ruta_gantt_png)
    generar_png_curva_s(totales_mes, acum_pct, meses, titulo_obra, ruta_curva_png, params=params)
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
        params,
    )

    total_pem = sum(c.importe_pem for c in programados)
    _, total_gg, total_bi, total_base, total_igic, total_presupuesto = params.calcular_resumen(total_pem)
    gg_lbl = formatear_pct_etiqueta(params.gg_pct)
    bi_lbl = formatear_pct_etiqueta(params.bi_pct)
    igic_lbl = formatear_pct_etiqueta(params.igic_pct)

    print(f"BC3 leído ({codificacion}): {ruta_bc3}")
    print(
        f"Obra: {titulo_obra} | Capítulos: {len(programados)} | "
        f"Plazo: {meses} meses ({meses * SEMANAS_POR_MES} semanas)"
    )
    print(
        f"PEM: {formatear_euros(total_pem)} | "
        f"{gg_lbl}% GG: {formatear_euros(total_gg)} | "
        f"{bi_lbl}% BI: {formatear_euros(total_bi)} | "
        f"Base: {formatear_euros(total_base)} | "
        f"{igic_lbl}% IGIC: {formatear_euros(total_igic)} | "
        f"Presupuesto: {formatear_euros(total_presupuesto)}"
    )
    print(f"Generado Excel Plan de Obra: {ruta_xlsx}")
    print(f"Generado Excel Cronograma: {ruta_cronograma_xlsx}")
    print(f"Generado Gantt PNG: {ruta_gantt_png}")
    print(f"Generado Curva S PNG: {ruta_curva_png}")
    print(f"Generado Word: {ruta_docx}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
