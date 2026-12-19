#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Generador de anejos fotográficos en Word (.docx) para proyectos de carreteras.

Soporta dos modos:
  - simple: fotos agrupadas por bloques, con tabla resumen inicial, emparejado
            automático de fotos verticales consecutivas y pie correlativo.
  - ficha:  reportes detallados con PK agrupados por bloques y subbloques
            (p. ej. meses), cabecera por ficha, cuadrícula de imágenes de
            2 columnas y tabla técnica de metadatos (omitiendo campos vacíos).
"""

from __future__ import annotations

import argparse
import io
import re
import sys
import unicodedata
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Tuple

from openpyxl import load_workbook
from PIL import Image, ImageOps
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor


COLOR_NEGRO = RGBColor(0x00, 0x00, 0x00)
COLOR_FONDO_CABECERA = "E6E6E6"
COLOR_FONDO_ETIQUETA = "F2F2F2"
COLOR_BORDE = "000000"


@dataclass
class FotoSimple:
    bloque: str
    imagen_ref: str
    descripcion: str
    contenido_bloque: str = ""
    ruta_resuelta: Optional[Path] = None
    numero: int = 0
    es_vertical: bool = False
    ancho_px: int = 0
    alto_px: int = 0
    buffer_jpeg: Optional[io.BytesIO] = None


@dataclass
class FichaReporte:
    bloque: str
    subbloque: str
    numero_ficha: str
    titulo_cabecera: str
    imagenes_ref: List[str] = field(default_factory=list)
    fecha_ubicacion: str = ""
    elemento_intervenido: str = ""
    medios_maquinaria: str = ""
    descripcion_tecnica: str = ""
    seguridad_control: str = ""


@dataclass
class ImagenProcesada:
    buffer_jpeg: io.BytesIO
    ancho_px: int
    alto_px: int
    es_vertical: bool
    ruta: Path


def normalizar_clave(texto: object) -> str:
    """Normaliza encabezados de columna del Excel (sin tildes, minúsculas, '_')."""
    if texto is None:
        return ""
    s = str(texto).strip().lower()
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = re.sub(r"[/\\|,.;:()\[\]{}]+", " ", s)
    s = re.sub(r"[\s\-]+", "_", s.strip())
    return s


def limpiar_valor(valor: object) -> str:
    """Convierte un valor de celda de Excel a texto limpio."""
    if valor is None:
        return ""
    if isinstance(valor, datetime):
        if valor.hour == 0 and valor.minute == 0 and valor.second == 0:
            return valor.strftime("%d/%m/%Y")
        return valor.strftime("%d/%m/%Y %H:%M")
    if isinstance(valor, date):
        return valor.strftime("%d/%m/%Y")
    if isinstance(valor, float) and valor.is_integer():
        return str(int(valor))
    return str(valor).strip()


def formatear_numero_ficha(raw: str) -> str:
    """Formatea un número de ficha a 2 dígitos si es entero (ej. '1' -> '01')."""
    texto = raw.strip()
    if not texto:
        return "00"
    try:
        num = float(texto)
        if num.is_integer():
            return f"{int(num):02d}"
    except ValueError:
        pass
    return texto


def obtener_campo(fila: Dict[str, str], alias: Sequence[str]) -> str:
    """Devuelve el primer valor no vacío encontrado entre los alias de columna."""
    for clave in alias:
        val = fila.get(clave, "")
        if val:
            return val
    return ""


def leer_excel(ruta_excel: Path, nombre_hoja: Optional[str] = None) -> List[Dict[str, str]]:
    """Lee un archivo Excel y devuelve una lista de diccionarios con claves normalizadas."""
    if not ruta_excel.is_file():
        raise FileNotFoundError(f"No se encontró el archivo Excel: {ruta_excel}")

    wb = load_workbook(filename=ruta_excel, data_only=True)
    try:
        if nombre_hoja:
            if nombre_hoja not in wb.sheetnames:
                raise ValueError(
                    f"La hoja '{nombre_hoja}' no existe en {ruta_excel.name}. "
                    f"Hojas disponibles: {', '.join(wb.sheetnames)}"
                )
            ws = wb[nombre_hoja]
        else:
            ws = wb.active

        filas_iter = ws.iter_rows(values_only=True)
        try:
            encabezados_raw = next(filas_iter)
        except StopIteration:
            return []

        encabezados = [normalizar_clave(h) for h in encabezados_raw]
        registros: List[Dict[str, str]] = []

        for fila_valores in filas_iter:
            if not any(v is not None and str(v).strip() != "" for v in fila_valores):
                continue
            registro: Dict[str, str] = {}
            for idx, clave in enumerate(encabezados):
                if not clave:
                    continue
                val = fila_valores[idx] if idx < len(fila_valores) else None
                registro[clave] = limpiar_valor(val)
            registros.append(registro)
        return registros
    finally:
        wb.close()


def resolver_ruta_imagen(
    referencia: str,
    carpeta_fotos: Optional[Path],
    carpeta_excel: Path,
) -> Optional[Path]:
    """Busca la ruta real de una imagen a partir del nombre/ruta del Excel."""
    ref = referencia.strip()
    if not ref:
        return None

    ruta_ref = Path(ref)
    if ruta_ref.is_absolute():
        return ruta_ref if ruta_ref.is_file() else None

    candidatos: List[Path] = []
    if carpeta_fotos:
        candidatos.append(carpeta_fotos / ruta_ref)
    candidatos.append(carpeta_excel / ruta_ref)
    candidatos.append(Path.cwd() / ruta_ref)

    for c in candidatos:
        if c.is_file():
            return c.resolve()
    return None


def procesar_imagen(ruta: Path, max_px: int = 1800) -> Optional[ImagenProcesada]:
    """Abre una imagen, corrige orientación EXIF y redimensiona sin deformar."""
    try:
        with Image.open(ruta) as img_raw:
            img = ImageOps.exif_transpose(img_raw)
            if img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info):
                fondo = Image.new("RGB", img.size, (255, 255, 255))
                img_rgba = img.convert("RGBA")
                fondo.paste(img_rgba, mask=img_rgba.split()[-1])
                img = fondo
            elif img.mode != "RGB":
                img = img.convert("RGB")

            ancho, alto = img.size
            if ancho <= 0 or alto <= 0:
                print(f"[AVISO] Imagen con dimensiones inválidas: {ruta}")
                return None

            if max_px > 0 and max(ancho, alto) > max_px:
                escala = max_px / float(max(ancho, alto))
                nuevo_ancho = max(1, int(round(ancho * escala)))
                nuevo_alto = max(1, int(round(alto * escala)))
                img = img.resize((nuevo_ancho, nuevo_alto), Image.Resampling.LANCZOS)
                ancho, alto = img.size

            buf = io.BytesIO()
            img.save(buf, format="JPEG", quality=88, optimize=True)
            buf.seek(0)

            return ImagenProcesada(
                buffer_jpeg=buf,
                ancho_px=ancho,
                alto_px=alto,
                es_vertical=alto > ancho,
                ruta=ruta,
            )
    except Exception as exc:
        print(f"[AVISO] No se pudo procesar la imagen '{ruta}': {exc}")
        return None


def calcular_dimensiones_cm(
    ancho_px: int,
    alto_px: int,
    max_ancho_cm: float,
    max_alto_cm: float,
) -> Tuple[float, float]:
    """Calcula ancho y alto en cm manteniendo la relación de aspecto original."""
    if ancho_px <= 0 or alto_px <= 0:
        return max_ancho_cm, max_alto_cm
    escala = min(max_ancho_cm / ancho_px, max_alto_cm / alto_px)
    return ancho_px * escala, alto_px * escala


# ---------------------------------------------------------------------------
# Utilidades XML / estilo para python-docx
# ---------------------------------------------------------------------------

def establecer_fuente_rfonts(elemento_rpr: OxmlElement, fuente: str) -> None:
    """Asigna la fuente en todos los slots XML (ascii, hAnsi, cs, eastAsia)."""
    rfonts = elemento_rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        elemento_rpr.insert(0, rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(attr), fuente)


def configurar_estilo_base(doc: Document, fuente: str, tamano_pt: float) -> None:
    """Configura la fuente, tamaño y color negro por defecto del documento."""
    for nombre_estilo in ("Normal",):
        if nombre_estilo in doc.styles:
            estilo = doc.styles[nombre_estilo]
            estilo.font.name = fuente
            estilo.font.size = Pt(tamano_pt)
            estilo.font.color.rgb = COLOR_NEGRO
            rpr = estilo.element.get_or_add_rPr()
            establecer_fuente_rfonts(rpr, fuente)


def configurar_pagina_por_defecto(doc: Document) -> None:
    """Establece A4 con márgenes de 2.0 cm cuando no se usa plantilla."""
    seccion = doc.sections[0]
    seccion.page_width = Cm(21.0)
    seccion.page_height = Cm(29.7)
    seccion.top_margin = Cm(2.0)
    seccion.bottom_margin = Cm(2.0)
    seccion.left_margin = Cm(2.0)
    seccion.right_margin = Cm(2.0)


def ancho_util_cm(doc: Document) -> float:
    """Devuelve el ancho imprimible de la primera sección en centímetros."""
    sec = doc.sections[0]
    ancho_emu = sec.page_width - sec.left_margin - sec.right_margin
    return float(ancho_emu) / 360000.0


def alto_util_cm(doc: Document) -> float:
    """Devuelve el alto imprimible de la primera sección en centímetros."""
    sec = doc.sections[0]
    alto_emu = sec.page_height - sec.top_margin - sec.bottom_margin
    return float(alto_emu) / 360000.0


def agregar_run(
    parrafo,
    texto: str,
    fuente: str,
    tamano_pt: float,
    negrita: bool = False,
    cursiva: bool = False,
):
    """Agrega un run con fuente, tamaño, color negro y estilos explícitos."""
    run = parrafo.add_run(texto)
    run.font.name = fuente
    run.font.size = Pt(tamano_pt)
    run.font.color.rgb = COLOR_NEGRO
    run.bold = negrita
    run.italic = cursiva
    rpr = run._r.get_or_add_rPr()
    establecer_fuente_rfonts(rpr, fuente)
    return run


def quitar_bordes_tabla(tabla) -> None:
    """Elimina todos los bordes visibles de una tabla."""
    tbl_pr = tabla._tbl.tblPr
    bordes_xml = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        "</w:tblBorders>"
    )
    existente = tbl_pr.find(qn("w:tblBorders"))
    if existente is not None:
        tbl_pr.remove(existente)
    tbl_pr.append(bordes_xml)


def aplicar_bordes_tabla(tabla, color: str = COLOR_BORDE, tamano: str = "4") -> None:
    """Aplica bordes finos uniformes a una tabla."""
    tbl_pr = tabla._tbl.tblPr
    bordes_xml = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{tamano}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="{tamano}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{tamano}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="{tamano}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="{tamano}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="single" w:sz="{tamano}" w:space="0" w:color="{color}"/>'
        "</w:tblBorders>"
    )
    existente = tbl_pr.find(qn("w:tblBorders"))
    if existente is not None:
        tbl_pr.remove(existente)
    tbl_pr.append(bordes_xml)


def sombrear_celda(celda, color_hex: str) -> None:
    """Aplica un color de fondo sólido a una celda."""
    tc_pr = celda._tc.get_or_add_tcPr()
    existente = tc_pr.find(qn("w:shd"))
    if existente is not None:
        tc_pr.remove(existente)
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
    tc_pr.append(shd)


def fijar_margenes_celda(celda, top: int = 80, bottom: int = 80, left: int = 120, right: int = 120) -> None:
    """Fija los márgenes internos (en dxa/twips) de una celda."""
    tc_pr = celda._tc.get_or_add_tcPr()
    existente = tc_pr.find(qn("w:tcMar"))
    if existente is not None:
        tc_pr.remove(existente)
    tc_mar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:top w:w="{top}" w:type="dxa"/>'
        f'<w:left w:w="{left}" w:type="dxa"/>'
        f'<w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'<w:right w:w="{right}" w:type="dxa"/>'
        "</w:tcMar>"
    )
    tc_pr.append(tc_mar)


def evitar_salto_fila(fila) -> None:
    """Evita que Word divida una fila de tabla entre dos páginas."""
    tr_pr = fila._tr.get_or_add_trPr()
    if tr_pr.find(qn("w:cantSplit")) is None:
        tr_pr.append(OxmlElement("w:cantSplit"))


def fijar_ancho_tabla_fijo(tabla, anchos_cm: Sequence[float]) -> None:
    """Configura layout fijo y anchos explícitos en cm para la tabla y sus columnas."""
    tabla.alignment = WD_TABLE_ALIGNMENT.CENTER
    tabla.autofit = False

    total_dxa = sum(int(round(a * 567)) for a in anchos_cm)
    tbl_pr = tabla._tbl.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(total_dxa))
    tbl_w.set(qn("w:type"), "dxa")

    tbl_layout = tbl_pr.find(qn("w:tblLayout"))
    if tbl_layout is None:
        tbl_layout = OxmlElement("w:tblLayout")
        tbl_pr.append(tbl_layout)
    tbl_layout.set(qn("w:type"), "fixed")

    tbl_grid = tabla._tbl.tblGrid
    if tbl_grid is not None:
        for child in list(tbl_grid):
            tbl_grid.remove(child)
        for ancho in anchos_cm:
            gc = OxmlElement("w:gridCol")
            gc.set(qn("w:w"), str(int(round(ancho * 567))))
            tbl_grid.append(gc)

    for fila in tabla.rows:
        for idx, ancho in enumerate(anchos_cm):
            if idx < len(fila.cells):
                celda = fila.cells[idx]
                celda.width = Cm(ancho)
                tc_pr = celda._tc.get_or_add_tcPr()
                tc_w = tc_pr.find(qn("w:tcW"))
                if tc_w is None:
                    tc_w = OxmlElement("w:tcW")
                    tc_pr.append(tc_w)
                tc_w.set(qn("w:w"), str(int(round(ancho * 567))))
                tc_w.set(qn("w:type"), "dxa")


def agregar_borde_inferior_parrafo(parrafo, color: str = COLOR_BORDE, tamano: str = "6") -> None:
    """Agrega una línea horizontal inferior bajo un párrafo (p. ej. encabezado de bloque)."""
    p_pr = parrafo._p.get_or_add_pPr()
    p_bdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:bottom w:val="single" w:sz="{tamano}" w:space="4" w:color="{color}"/>'
        "</w:pBdr>"
    )
    existente = p_pr.find(qn("w:pBdr"))
    if existente is not None:
        p_pr.remove(existente)
    p_pr.append(p_bdr)


def repetir_fila_cabecera(fila) -> None:
    """Marca una fila como encabezado repetible en saltos de página."""
    tr_pr = fila._tr.get_or_add_trPr()
    if tr_pr.find(qn("w:tblHeader")) is None:
        tr_pr.append(OxmlElement("w:tblHeader"))


# ---------------------------------------------------------------------------
# Modo SIMPLE
# ---------------------------------------------------------------------------

def construir_datos_simple(
    registros: List[Dict[str, str]],
    carpeta_fotos: Optional[Path],
    carpeta_excel: Path,
    max_px: int,
) -> Tuple[List[Tuple[str, List[FotoSimple]]], int]:
    """Agrupa las filas del Excel por bloque, resuelve y procesa imágenes."""
    orden_bloques: List[str] = []
    grupos: Dict[str, List[FotoSimple]] = defaultdict(list)
    contador_faltantes = 0
    correlativo = 0

    for idx, fila in enumerate(registros, start=2):
        bloque = obtener_campo(fila, ("bloque", "fase", "seccion")) or "SIN BLOQUE"
        imagen_ref = obtener_campo(
            fila,
            ("imagen", "archivo", "foto", "nombre_archivo", "fichero", "ruta_imagen", "imagenes"),
        )
        descripcion = obtener_campo(
            fila,
            ("descripcion", "pie_de_foto", "pie_foto", "titulo", "detalle"),
        )
        contenido_bloque = obtener_campo(
            fila,
            ("contenido_bloque", "resumen_bloque", "contenido"),
        )

        if not imagen_ref:
            print(f"[AVISO] Fila {idx}: falta el nombre de la imagen. Se omite.")
            contador_faltantes += 1
            continue

        ruta = resolver_ruta_imagen(imagen_ref, carpeta_fotos, carpeta_excel)
        if not ruta:
            print(f"[AVISO] Fila {idx}: no se encontró la imagen '{imagen_ref}'. Se omite.")
            contador_faltantes += 1
            continue

        procesada = procesar_imagen(ruta, max_px=max_px)
        if not procesada:
            contador_faltantes += 1
            continue

        correlativo += 1
        foto = FotoSimple(
            bloque=bloque,
            imagen_ref=imagen_ref,
            descripcion=descripcion or ruta.stem,
            contenido_bloque=contenido_bloque,
            ruta_resuelta=ruta,
            numero=correlativo,
            es_vertical=procesada.es_vertical,
            ancho_px=procesada.ancho_px,
            alto_px=procesada.alto_px,
            buffer_jpeg=procesada.buffer_jpeg,
        )

        if bloque not in grupos:
            orden_bloques.append(bloque)
        grupos[bloque].append(foto)

    resultado = [(b, grupos[b]) for b in orden_bloques]
    return resultado, contador_faltantes


def generar_anejo_simple(
    doc: Document,
    bloques: List[Tuple[str, List[FotoSimple]]],
    titulo: str,
    fuente: str,
    tamano_pt: float,
) -> None:
    """Genera el cuerpo del documento Word en modo simple."""
    ancho_cm = ancho_util_cm(doc)
    alto_cm = alto_util_cm(doc)

    # Título principal
    p_titulo = doc.add_paragraph()
    p_titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_titulo.paragraph_format.space_before = Pt(0)
    p_titulo.paragraph_format.space_after = Pt(12)
    agregar_run(p_titulo, titulo.upper(), fuente, tamano_pt + 2, negrita=True)

    # Tabla resumen inicial
    p_res = doc.add_paragraph()
    p_res.paragraph_format.space_before = Pt(4)
    p_res.paragraph_format.space_after = Pt(6)
    p_res.paragraph_format.keep_with_next = True
    agregar_run(p_res, "RESUMEN DEL REGISTRO FOTOGRÁFICO", fuente, tamano_pt, negrita=True)

    if bloques:
        tabla_res = doc.add_table(rows=1 + len(bloques), cols=3)
        aplicar_bordes_tabla(tabla_res)
        anchos_res = [ancho_cm * 0.30, ancho_cm * 0.22, ancho_cm * 0.48]
        fijar_ancho_tabla_fijo(tabla_res, anchos_res)

        cabeceras = ["Fase del registro", "Rango de fotografías", "Contenido"]
        fila_hdr = tabla_res.rows[0]
        repetir_fila_cabecera(fila_hdr)
        evitar_salto_fila(fila_hdr)
        for i, texto_hdr in enumerate(cabeceras):
            celda = fila_hdr.cells[i]
            sombrear_celda(celda, COLOR_FONDO_CABECERA)
            fijar_margenes_celda(celda, top=90, bottom=90, left=110, right=110)
            celda.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = celda.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if i == 1 else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            agregar_run(p, texto_hdr, fuente, tamano_pt, negrita=True)

        for row_idx, (nombre_bloque, fotos) in enumerate(bloques, start=1):
            fila_tbl = tabla_res.rows[row_idx]
            evitar_salto_fila(fila_tbl)

            primera = fotos[0].numero
            ultima = fotos[-1].numero
            if primera == ultima:
                rango_txt = f"Fotografía {primera:02d}"
            else:
                rango_txt = f"Fotografías {primera:02d} – {ultima:02d}"

            contenido_explicitos = [f.contenido_bloque for f in fotos if f.contenido_bloque]
            if contenido_explicitos:
                contenido_txt = contenido_explicitos[0]
            else:
                contenido_txt = "; ".join(f.descripcion.rstrip(".") for f in fotos) + "."

            valores = [nombre_bloque, rango_txt, contenido_txt]
            for col_idx, val in enumerate(valores):
                celda = fila_tbl.cells[col_idx]
                fijar_margenes_celda(celda, top=80, bottom=80, left=110, right=110)
                celda.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                p = celda.paragraphs[0]
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER if col_idx == 1 else WD_ALIGN_PARAGRAPH.LEFT
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                agregar_run(p, val, fuente, tamano_pt, negrita=(col_idx == 0))

    # Espaciado tras la tabla resumen
    p_sep = doc.add_paragraph()
    p_sep.paragraph_format.space_before = Pt(0)
    p_sep.paragraph_format.space_after = Pt(6)

    # Bloques de fotografías
    max_ancho_ind = min(ancho_cm * 0.94, 15.5)
    max_alto_ind = min(alto_cm * 0.42, 10.5)

    separacion_cm = 0.5
    ancho_col_par = (ancho_cm - separacion_cm) / 2.0
    max_ancho_par = ancho_col_par * 0.96
    max_alto_par = min(alto_cm * 0.44, 10.8)

    for nombre_bloque, fotos in bloques:
        p_blq = doc.add_paragraph()
        p_blq.paragraph_format.space_before = Pt(14)
        p_blq.paragraph_format.space_after = Pt(8)
        p_blq.paragraph_format.keep_with_next = True
        agregar_run(p_blq, nombre_bloque, fuente, tamano_pt + 1, negrita=True)
        agregar_borde_inferior_parrafo(p_blq)

        i = 0
        while i < len(fotos):
            actual = fotos[i]
            # Si dos fotos consecutivas del mismo bloque son verticales, emparejarlas
            if actual.es_vertical and i + 1 < len(fotos) and fotos[i + 1].es_vertical:
                siguiente = fotos[i + 1]
                _insertar_par_vertical_simple(
                    doc=doc,
                    foto_izq=actual,
                    foto_der=siguiente,
                    ancho_col_cm=ancho_col_par,
                    separacion_cm=separacion_cm,
                    max_ancho_img_cm=max_ancho_par,
                    max_alto_img_cm=max_alto_par,
                    fuente=fuente,
                    tamano_pt=tamano_pt,
                )
                i += 2
            else:
                _insertar_foto_individual_simple(
                    doc=doc,
                    foto=actual,
                    max_ancho_img_cm=max_ancho_ind,
                    max_alto_img_cm=max_alto_ind,
                    fuente=fuente,
                    tamano_pt=tamano_pt,
                )
                i += 1


def _insertar_foto_individual_simple(
    doc: Document,
    foto: FotoSimple,
    max_ancho_img_cm: float,
    max_alto_img_cm: float,
    fuente: str,
    tamano_pt: float,
) -> None:
    """Inserta una foto centrada y su pie de foto correlativo."""
    ancho_img, alto_img = calcular_dimensiones_cm(
        foto.ancho_px, foto.alto_px, max_ancho_img_cm, max_alto_img_cm
    )

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(6)
    p_img.paragraph_format.space_after = Pt(4)
    p_img.paragraph_format.keep_with_next = True
    foto.buffer_jpeg.seek(0)
    run_img = p_img.add_run()
    run_img.add_picture(foto.buffer_jpeg, width=Cm(ancho_img), height=Cm(alto_img))

    p_pie = doc.add_paragraph()
    p_pie.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_pie.paragraph_format.space_before = Pt(0)
    p_pie.paragraph_format.space_after = Pt(10)
    agregar_run(p_pie, f"Fotografía {foto.numero:02d}. ", fuente, tamano_pt, negrita=True)
    agregar_run(p_pie, foto.descripcion, fuente, tamano_pt)


def _insertar_par_vertical_simple(
    doc: Document,
    foto_izq: FotoSimple,
    foto_der: FotoSimple,
    ancho_col_cm: float,
    separacion_cm: float,
    max_ancho_img_cm: float,
    max_alto_img_cm: float,
    fuente: str,
    tamano_pt: float,
) -> None:
    """Coloca dos fotos verticales consecutivas lado a lado en una tabla sin bordes."""
    tabla = doc.add_table(rows=2, cols=3)
    quitar_bordes_tabla(tabla)
    fijar_ancho_tabla_fijo(tabla, [ancho_col_cm, separacion_cm, ancho_col_cm])

    evitar_salto_fila(tabla.rows[0])
    evitar_salto_fila(tabla.rows[1])

    for col_idx, foto in ((0, foto_izq), (2, foto_der)):
        ancho_img, alto_img = calcular_dimensiones_cm(
            foto.ancho_px, foto.alto_px, max_ancho_img_cm, max_alto_img_cm
        )

        # Celda de imagen
        c_img = tabla.rows[0].cells[col_idx]
        fijar_margenes_celda(c_img, top=40, bottom=40, left=20, right=20)
        c_img.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p_img = c_img.paragraphs[0]
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.paragraph_format.space_before = Pt(2)
        p_img.paragraph_format.space_after = Pt(2)
        p_img.paragraph_format.keep_with_next = True
        foto.buffer_jpeg.seek(0)
        run_img = p_img.add_run()
        run_img.add_picture(foto.buffer_jpeg, width=Cm(ancho_img), height=Cm(alto_img))

        # Celda de pie de foto
        c_pie = tabla.rows[1].cells[col_idx]
        fijar_margenes_celda(c_pie, top=20, bottom=80, left=30, right=30)
        c_pie.vertical_alignment = WD_ALIGN_VERTICAL.TOP
        p_pie = c_pie.paragraphs[0]
        p_pie.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_pie.paragraph_format.space_before = Pt(2)
        p_pie.paragraph_format.space_after = Pt(4)
        agregar_run(p_pie, f"Fotografía {foto.numero:02d}. ", fuente, tamano_pt, negrita=True)
        agregar_run(p_pie, foto.descripcion, fuente, tamano_pt)

    # Limpiar celda separadora central
    for fila in tabla.rows:
        fijar_margenes_celda(fila.cells[1], top=0, bottom=0, left=0, right=0)

    p_esp = doc.add_paragraph()
    p_esp.paragraph_format.space_before = Pt(0)
    p_esp.paragraph_format.space_after = Pt(6)


# ---------------------------------------------------------------------------
# Modo FICHA
# ---------------------------------------------------------------------------

def construir_datos_ficha(
    registros: List[Dict[str, str]],
) -> List[Tuple[str, List[Tuple[str, List[FichaReporte]]]]]:
    """Agrupa las filas del Excel por bloque, subbloque y numero_ficha."""
    orden_bloques: List[str] = []
    bloques: Dict[str, List[str]] = defaultdict(list)
    subbloques_fichas: Dict[Tuple[str, str], List[FichaReporte]] = defaultdict(list)
    mapa_fichas: Dict[Tuple[str, str, str], FichaReporte] = {}

    for idx, fila in enumerate(registros, start=2):
        bloque = obtener_campo(fila, ("bloque", "fase", "seccion")) or "SIN BLOQUE"
        subbloque = obtener_campo(fila, ("subbloque", "mes", "periodo", "sub_bloque"))
        num_ficha_raw = obtener_campo(fila, ("numero_ficha", "n_ficha", "num_ficha", "ficha", "id_ficha"))
        num_ficha = formatear_numero_ficha(num_ficha_raw) if num_ficha_raw else f"{idx - 1:02d}"

        titulo_cab = obtener_campo(
            fila,
            ("titulo_cabecera", "titulo", "cabecera", "asunto", "actividad"),
        )

        imagenes_raw = obtener_campo(
            fila,
            ("imagenes", "imagen", "archivo", "archivos", "fotos", "foto", "nombre_archivo", "fichero"),
        )
        lista_imgs = [p.strip() for p in imagenes_raw.split(";") if p.strip()] if imagenes_raw else []

        fecha_ubicacion = obtener_campo(fila, ("fecha_ubicacion", "fecha_y_ubicacion"))
        if not fecha_ubicacion:
            partes_fu = []
            fecha = obtener_campo(fila, ("fecha",))
            ubicacion = obtener_campo(fila, ("ubicacion", "localizacion", "tramo"))
            pk = obtener_campo(fila, ("pk", "progresiva"))
            if fecha:
                partes_fu.append(fecha)
            if pk:
                partes_fu.append(pk if pk.upper().startswith("PK") else f"PK {pk}")
            if ubicacion:
                partes_fu.append(ubicacion)
            fecha_ubicacion = " | ".join(partes_fu)

        elemento = obtener_campo(fila, ("elemento_intervenido", "elemento", "unidad_obra"))
        medios = obtener_campo(fila, ("medios_maquinaria", "medios", "maquinaria", "equipos"))
        descripcion = obtener_campo(fila, ("descripcion_tecnica", "descripcion", "detalle", "observaciones"))
        seguridad = obtener_campo(fila, ("seguridad_y_control", "seguridad_control", "seguridad", "control_calidad"))

        clave_ficha = (bloque, subbloque, num_ficha)
        if clave_ficha not in mapa_fichas:
            ficha = FichaReporte(
                bloque=bloque,
                subbloque=subbloque,
                numero_ficha=num_ficha,
                titulo_cabecera=titulo_cab,
                imagenes_ref=list(lista_imgs),
                fecha_ubicacion=fecha_ubicacion,
                elemento_intervenido=elemento,
                medios_maquinaria=medios,
                descripcion_tecnica=descripcion,
                seguridad_control=seguridad,
            )
            mapa_fichas[clave_ficha] = ficha
            if bloque not in bloques:
                orden_bloques.append(bloque)
            if subbloque not in bloques[bloque]:
                bloques[bloque].append(subbloque)
            subbloques_fichas[(bloque, subbloque)].append(ficha)
        else:
            ficha = mapa_fichas[clave_ficha]
            for img in lista_imgs:
                if img not in ficha.imagenes_ref:
                    ficha.imagenes_ref.append(img)
            if not ficha.titulo_cabecera and titulo_cab:
                ficha.titulo_cabecera = titulo_cab
            if not ficha.fecha_ubicacion and fecha_ubicacion:
                ficha.fecha_ubicacion = fecha_ubicacion
            if not ficha.elemento_intervenido and elemento:
                ficha.elemento_intervenido = elemento
            if not ficha.medios_maquinaria and medios:
                ficha.medios_maquinaria = medios
            if not ficha.descripcion_tecnica and descripcion:
                ficha.descripcion_tecnica = descripcion
            if not ficha.seguridad_control and seguridad:
                ficha.seguridad_control = seguridad

    resultado: List[Tuple[str, List[Tuple[str, List[FichaReporte]]]]] = []
    for blq in orden_bloques:
        lista_sub = [(sub, subbloques_fichas[(blq, sub)]) for sub in bloques[blq]]
        resultado.append((blq, lista_sub))
    return resultado


def generar_anejo_ficha(
    doc: Document,
    bloques: List[Tuple[str, List[Tuple[str, List[FichaReporte]]]]],
    carpeta_fotos: Optional[Path],
    carpeta_excel: Path,
    titulo: str,
    fuente: str,
    tamano_pt: float,
    max_px: int,
) -> int:
    """Genera el cuerpo del documento Word en modo ficha. Devuelve nº de avisos."""
    ancho_cm = ancho_util_cm(doc)
    alto_cm = alto_util_cm(doc)
    contador_faltantes = 0

    # Título principal
    p_titulo = doc.add_paragraph()
    p_titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_titulo.paragraph_format.space_before = Pt(0)
    p_titulo.paragraph_format.space_after = Pt(12)
    agregar_run(p_titulo, titulo.upper(), fuente, tamano_pt + 2, negrita=True)

    for nombre_bloque, subbloques in bloques:
        p_blq = doc.add_paragraph()
        p_blq.paragraph_format.space_before = Pt(12)
        p_blq.paragraph_format.space_after = Pt(6)
        p_blq.paragraph_format.keep_with_next = True
        agregar_run(p_blq, nombre_bloque, fuente, tamano_pt + 1, negrita=True)
        agregar_borde_inferior_parrafo(p_blq)

        for nombre_subbloque, fichas in subbloques:
            if nombre_subbloque:
                p_sub = doc.add_paragraph()
                p_sub.paragraph_format.space_before = Pt(8)
                p_sub.paragraph_format.space_after = Pt(6)
                p_sub.paragraph_format.keep_with_next = True
                agregar_run(p_sub, nombre_subbloque, fuente, tamano_pt, negrita=True)

            for ficha in fichas:
                imagenes_ok: List[ImagenProcesada] = []
                for ref in ficha.imagenes_ref:
                    ruta = resolver_ruta_imagen(ref, carpeta_fotos, carpeta_excel)
                    if not ruta:
                        print(
                            f"[AVISO] Ficha N.º {ficha.numero_ficha}: "
                            f"no se encontró la imagen '{ref}'. Se omite."
                        )
                        contador_faltantes += 1
                        continue
                    proc = procesar_imagen(ruta, max_px=max_px)
                    if not proc:
                        contador_faltantes += 1
                        continue
                    imagenes_ok.append(proc)

                _insertar_ficha(
                    doc=doc,
                    ficha=ficha,
                    imagenes=imagenes_ok,
                    ancho_cm=ancho_cm,
                    alto_cm=alto_cm,
                    fuente=fuente,
                    tamano_pt=tamano_pt,
                )

    return contador_faltantes


def _insertar_ficha(
    doc: Document,
    ficha: FichaReporte,
    imagenes: List[ImagenProcesada],
    ancho_cm: float,
    alto_cm: float,
    fuente: str,
    tamano_pt: float,
) -> None:
    """Inserta cabecera, cuadrícula de imágenes y tabla técnica para una ficha."""
    # Cabecera de la ficha
    cabecera_txt = f"REPORTE FOTOGRÁFICO N.º {ficha.numero_ficha}"
    if ficha.titulo_cabecera:
        cabecera_txt += f" | {ficha.titulo_cabecera}"

    t_cab = doc.add_table(rows=1, cols=1)
    aplicar_bordes_tabla(t_cab)
    fijar_ancho_tabla_fijo(t_cab, [ancho_cm])
    evitar_salto_fila(t_cab.rows[0])
    celda_cab = t_cab.rows[0].cells[0]
    sombrear_celda(celda_cab, COLOR_FONDO_CABECERA)
    fijar_margenes_celda(celda_cab, top=90, bottom=90, left=120, right=120)
    p_cab = celda_cab.paragraphs[0]
    p_cab.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_cab.paragraph_format.space_before = Pt(0)
    p_cab.paragraph_format.space_after = Pt(0)
    p_cab.paragraph_format.keep_with_next = True
    agregar_run(p_cab, cabecera_txt, fuente, tamano_pt, negrita=True)

    # Bloque de imágenes
    if len(imagenes) == 1:
        img = imagenes[0]
        w_cm, h_cm = calcular_dimensiones_cm(
            img.ancho_px, img.alto_px, ancho_cm * 0.92, min(alto_cm * 0.40, 10.0)
        )
        t_img = doc.add_table(rows=1, cols=1)
        aplicar_bordes_tabla(t_img)
        fijar_ancho_tabla_fijo(t_img, [ancho_cm])
        evitar_salto_fila(t_img.rows[0])
        c_img = t_img.rows[0].cells[0]
        fijar_margenes_celda(c_img, top=100, bottom=100, left=100, right=100)
        c_img.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p_img = c_img.paragraphs[0]
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.paragraph_format.space_before = Pt(0)
        p_img.paragraph_format.space_after = Pt(0)
        p_img.paragraph_format.keep_with_next = True
        img.buffer_jpeg.seek(0)
        p_img.add_run().add_picture(img.buffer_jpeg, width=Cm(w_cm), height=Cm(h_cm))

    elif len(imagenes) > 1:
        num_filas_img = (len(imagenes) + 1) // 2
        col_w = ancho_cm / 2.0
        max_w_celda = col_w - 0.5
        max_h_celda = min(alto_cm * 0.30, 7.8)

        t_img = doc.add_table(rows=num_filas_img, cols=2)
        aplicar_bordes_tabla(t_img)
        fijar_ancho_tabla_fijo(t_img, [col_w, col_w])

        for r_idx in range(num_filas_img):
            fila_tbl = t_img.rows[r_idx]
            evitar_salto_fila(fila_tbl)
            idx_izq = r_idx * 2
            idx_der = idx_izq + 1

            # Si es la última fila y solo queda una imagen, combinar las 2 columnas
            if idx_der >= len(imagenes):
                c_merged = fila_tbl.cells[0].merge(fila_tbl.cells[1])
                img = imagenes[idx_izq]
                w_cm, h_cm = calcular_dimensiones_cm(
                    img.ancho_px, img.alto_px, ancho_cm * 0.90, max_h_celda
                )
                fijar_margenes_celda(c_merged, top=80, bottom=80, left=80, right=80)
                c_merged.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                p_img = c_merged.paragraphs[0]
                p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_img.paragraph_format.space_before = Pt(0)
                p_img.paragraph_format.space_after = Pt(0)
                if r_idx == num_filas_img - 1:
                    p_img.paragraph_format.keep_with_next = True
                img.buffer_jpeg.seek(0)
                p_img.add_run().add_picture(img.buffer_jpeg, width=Cm(w_cm), height=Cm(h_cm))
            else:
                for col_idx, img_idx in ((0, idx_izq), (1, idx_der)):
                    img = imagenes[img_idx]
                    w_cm, h_cm = calcular_dimensiones_cm(
                        img.ancho_px, img.alto_px, max_w_celda, max_h_celda
                    )
                    celda = fila_tbl.cells[col_idx]
                    fijar_margenes_celda(celda, top=80, bottom=80, left=70, right=70)
                    celda.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                    p_img = celda.paragraphs[0]
                    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p_img.paragraph_format.space_before = Pt(0)
                    p_img.paragraph_format.space_after = Pt(0)
                    if r_idx == num_filas_img - 1:
                        p_img.paragraph_format.keep_with_next = True
                    img.buffer_jpeg.seek(0)
                    p_img.add_run().add_picture(img.buffer_jpeg, width=Cm(w_cm), height=Cm(h_cm))

    # Tabla de metadatos (omitiendo campos vacíos)
    campos_ficha = [
        ("FECHA Y UBICACIÓN", ficha.fecha_ubicacion),
        ("ELEMENTO INTERVENIDO", ficha.elemento_intervenido),
        ("MEDIOS / MAQUINARIA", ficha.medios_maquinaria),
        ("DESCRIPCIÓN TÉCNICA", ficha.descripcion_tecnica),
        ("SEGURIDAD Y CONTROL", ficha.seguridad_control),
    ]
    campos_activos = [(etq, val) for etq, val in campos_ficha if val]

    if campos_activos:
        t_datos = doc.add_table(rows=len(campos_activos), cols=2)
        aplicar_bordes_tabla(t_datos)
        fijar_ancho_tabla_fijo(t_datos, [ancho_cm * 0.28, ancho_cm * 0.72])

        for idx_campo, (etiqueta, valor) in enumerate(campos_activos):
            fila_tbl = t_datos.rows[idx_campo]
            evitar_salto_fila(fila_tbl)

            c_etq = fila_tbl.cells[0]
            sombrear_celda(c_etq, COLOR_FONDO_ETIQUETA)
            fijar_margenes_celda(c_etq, top=75, bottom=75, left=110, right=100)
            c_etq.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p_etq = c_etq.paragraphs[0]
            p_etq.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p_etq.paragraph_format.space_before = Pt(0)
            p_etq.paragraph_format.space_after = Pt(0)
            agregar_run(p_etq, etiqueta, fuente, tamano_pt, negrita=True)

            c_val = fila_tbl.cells[1]
            fijar_margenes_celda(c_val, top=75, bottom=75, left=110, right=110)
            c_val.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p_val = c_val.paragraphs[0]
            p_val.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p_val.paragraph_format.space_before = Pt(0)
            p_val.paragraph_format.space_after = Pt(0)
            agregar_run(p_val, valor, fuente, tamano_pt)

    # Separación entre fichas
    p_sep = doc.add_paragraph()
    p_sep.paragraph_format.space_before = Pt(0)
    p_sep.paragraph_format.space_after = Pt(12)


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def construir_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Genera un anejo fotográfico en Word (.docx) desde un índice Excel.",
    )
    parser.add_argument(
        "--modo",
        required=True,
        choices=("simple", "ficha"),
        help="Modo de generación: 'simple' (agrupado por bloques) o 'ficha' (reportes con PK).",
    )
    parser.add_argument(
        "--excel",
        required=True,
        type=Path,
        help="Ruta al archivo Excel (.xlsx) con el índice de fotografías o fichas.",
    )
    parser.add_argument(
        "--salida",
        required=True,
        type=Path,
        help="Ruta del archivo Word (.docx) de salida.",
    )
    parser.add_argument(
        "--carpeta-fotos",
        type=Path,
        default=None,
        help="Carpeta base donde se encuentran las imágenes (por defecto, la del Excel).",
    )
    parser.add_argument(
        "--plantilla",
        type=Path,
        default=None,
        help="Plantilla Word (.docx) opcional (p. ej. en plantillas/) para conservar encabezados, pies y márgenes.",
    )
    parser.add_argument(
        "--hoja",
        type=str,
        default=None,
        help="Nombre opcional de la hoja del Excel (por defecto, la hoja activa).",
    )
    parser.add_argument(
        "--titulo",
        type=str,
        default="ANEJO FOTOGRÁFICO",
        help="Título principal del anejo (por defecto: 'ANEJO FOTOGRÁFICO').",
    )
    parser.add_argument(
        "--fuente",
        type=str,
        default="Arial",
        help="Tipografía del documento (por defecto: Arial).",
    )
    parser.add_argument(
        "--tamano",
        type=float,
        default=11.0,
        help="Tamaño base de fuente en puntos (por defecto: 11).",
    )
    parser.add_argument(
        "--max-px",
        type=int,
        default=1800,
        help="Dimensión máxima en píxeles al redimensionar imágenes (por defecto: 1800).",
    )
    return parser


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = construir_parser()
    args = parser.parse_args(argv)

    ruta_excel: Path = args.excel
    ruta_salida: Path = args.salida
    carpeta_excel = ruta_excel.resolve().parent
    carpeta_fotos: Optional[Path] = args.carpeta_fotos.resolve() if args.carpeta_fotos else None

    if args.plantilla:
        if not args.plantilla.is_file():
            print(f"[ERROR] No se encontró la plantilla: {args.plantilla}", file=sys.stderr)
            return 1
        doc = Document(str(args.plantilla))
    else:
        doc = Document()
        configurar_pagina_por_defecto(doc)

    configurar_estilo_base(doc, fuente=args.fuente, tamano_pt=args.tamano)

    try:
        registros = leer_excel(ruta_excel, nombre_hoja=args.hoja)
    except Exception as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 1

    if not registros:
        print(f"[AVISO] El archivo Excel '{ruta_excel}' no contiene filas de datos.")

    if args.modo == "simple":
        bloques, faltantes = construir_datos_simple(
            registros=registros,
            carpeta_fotos=carpeta_fotos,
            carpeta_excel=carpeta_excel,
            max_px=args.max_px,
        )
        total_fotos = sum(len(fs) for _, fs in bloques)
        generar_anejo_simple(
            doc=doc,
            bloques=bloques,
            titulo=args.titulo,
            fuente=args.fuente,
            tamano_pt=args.tamano,
        )
        resumen = f"{total_fotos} fotografías en {len(bloques)} bloque(s)"
    else:
        bloques_ficha = construir_datos_ficha(registros)
        faltantes = generar_anejo_ficha(
            doc=doc,
            bloques=bloques_ficha,
            carpeta_fotos=carpeta_fotos,
            carpeta_excel=carpeta_excel,
            titulo=args.titulo,
            fuente=args.fuente,
            tamano_pt=args.tamano,
            max_px=args.max_px,
        )
        total_fichas = sum(
            len(fichas) for _, subs in bloques_ficha for _, fichas in subs
        )
        resumen = f"{total_fichas} ficha(s) en {len(bloques_ficha)} bloque(s)"

    ruta_salida.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(ruta_salida))

    print(f"[OK] Anejo generado correctamente: {ruta_salida}")
    print(f"     Modo: {args.modo} | Contenido: {resumen} | Fuente: {args.fuente} {args.tamano:g} pt")
    if faltantes > 0:
        print(f"     Avisos de imágenes faltantes o no procesables: {faltantes}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
