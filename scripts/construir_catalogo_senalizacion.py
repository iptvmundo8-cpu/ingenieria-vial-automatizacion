#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Construye los catálogos normativos locales (JSON + PNG) para señalización vial.

Procesa de forma offline los 3 PDF normativos de `plantillas/normativa/`:
  1. `MARCAS VIALES.pdf` (Borrador Norma 8.2-IC, marzo 2020) ->
     `catalogo_senalizacion/catalogo_marcas_8_2_ic.json` y
     `catalogo_senalizacion/imagenes/marcas/<CODIGO>.png`
  2. `BOE-A-2025-12199.pdf` (Real Decreto 465/2025, Anexo I) y `norma81ic.pdf`
     (Norma 8.1-IC Señalización vertical) ->
     `catalogo_senalizacion/catalogo_vertical_rd465_8_1_ic.json` y
     `catalogo_senalizacion/imagenes/verticales/<CODIGO>.png`

Como respaldo gráfico de recorte (solo si alguna figura no se puede extraer
limpiamente del PDF oficial), utiliza las imágenes embebidas en
`plantillas/Anejo 8. Señalización_RB.docx`.
"""

from __future__ import annotations

import argparse
import io
import json
import re
import sys
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import pypdfium2 as pdfium
from PIL import Image, ImageChops, ImageOps
from pypdf import PdfReader
from pypdf.generic import ContentStream


# ==============================================================================
# RUTAS POR DEFECTO
# ==============================================================================
BASE_DIR = Path(__file__).resolve().parent.parent
DIR_NORMATIVA = BASE_DIR / "plantillas" / "normativa"
PDF_MARCAS_DEF = DIR_NORMATIVA / "MARCAS VIALES.pdf"
PDF_81IC_DEF = DIR_NORMATIVA / "norma81ic.pdf"
PDF_BOE_DEF = DIR_NORMATIVA / "BOE-A-2025-12199.pdf"
DOCX_RESPALDO_DEF = BASE_DIR / "plantillas" / "Anejo 8. Señalización_RB.docx"

DIR_CATALOGO = BASE_DIR / "catalogo_senalizacion"
DIR_IMG_MARCAS = DIR_CATALOGO / "imagenes" / "marcas"
DIR_IMG_VERTICALES = DIR_CATALOGO / "imagenes" / "verticales"
JSON_MARCAS = DIR_CATALOGO / "catalogo_marcas_8_2_ic.json"
JSON_VERTICAL = DIR_CATALOGO / "catalogo_vertical_rd465_8_1_ic.json"


# ==============================================================================
# UTILIDADES GEOMÉTRICAS Y DE IMAGEN
# ==============================================================================
def _mat_mul(a: List[float], b: List[float]) -> List[float]:
    """Multiplica dos matrices afines PDF [a, b, c, d, e, f] (a * b)."""
    return [
        a[0] * b[0] + a[2] * b[1],
        a[1] * b[0] + a[3] * b[1],
        a[0] * b[2] + a[2] * b[3],
        a[1] * b[2] + a[3] * b[3],
        a[0] * b[4] + a[2] * b[5] + a[4],
        a[1] * b[4] + a[3] * b[5] + a[5],
    ]


def _transform_unit_square(ctm: List[float]) -> Tuple[float, float, float, float]:
    """Devuelve el bbox (x0, y0, x1, y1) del cuadrado unidad [0,1]^2 transformado."""
    pts = [
        (ctm[4], ctm[5]),
        (ctm[0] + ctm[4], ctm[1] + ctm[5]),
        (ctm[2] + ctm[4], ctm[3] + ctm[5]),
        (ctm[0] + ctm[2] + ctm[4], ctm[1] + ctm[3] + ctm[5]),
    ]
    xs = [p[0] for p in pts]
    ys = [p[1] for p in pts]
    return min(xs), min(ys), max(xs), max(ys)


def _extraer_bboxes_imagenes(page: Any, reader: PdfReader) -> List[Dict[str, Any]]:
    """Recorre recursivamente los Form XObjects de una página pypdf y devuelve
    el bbox en coordenadas de página (x0, y0, x1, y1) de cada imagen raster `Do`."""
    resultados: List[Dict[str, Any]] = []

    def _walk(stream_obj: Any, resources: Any, base_ctm: List[float], depth: int = 0) -> None:
        if depth > 6 or not resources or "/XObject" not in resources:
            return
        xobjs = resources["/XObject"].get_object()
        try:
            cs = ContentStream(stream_obj, reader)
        except Exception:
            return
        ctm_stack = [base_ctm[:]]
        for ops, op in cs.operations:
            ob = op if isinstance(op, bytes) else op.encode()
            if ob == b"q":
                ctm_stack.append(ctm_stack[-1][:])
            elif ob == b"Q":
                if len(ctm_stack) > 1:
                    ctm_stack.pop()
            elif ob == b"cm" and len(ops) == 6:
                m = [float(x) for x in ops]
                ctm_stack[-1] = _mat_mul(ctm_stack[-1], m)
            elif ob == b"Do" and ops:
                nm = str(ops[0])
                if nm not in xobjs:
                    continue
                target = xobjs[nm].get_object()
                subtype = target.get("/Subtype")
                if subtype == "/Image":
                    bbox = _transform_unit_square(ctm_stack[-1])
                    w = bbox[2] - bbox[0]
                    h = bbox[3] - bbox[1]
                    if w > 5 and h > 5:
                        resultados.append({
                            "name": nm,
                            "bbox": bbox,
                            "w": w,
                            "h": h,
                            "xc": 0.5 * (bbox[0] + bbox[2]),
                            "yc": 0.5 * (bbox[1] + bbox[3]),
                            "rotated": ctm_stack[-1][0] < 0 or ctm_stack[-1][3] < 0,
                        })
                elif subtype == "/Form":
                    f_mat_raw = target.get("/Matrix")
                    f_mat = [float(x) for x in f_mat_raw] if f_mat_raw else [1, 0, 0, 1, 0, 0]
                    new_ctm = _mat_mul(ctm_stack[-1], f_mat)
                    f_res = target.get("/Resources")
                    _walk(target, f_res, new_ctm, depth + 1)

    res = page.get("/Resources")
    if res:
        _walk(page.get_contents(), res.get_object(), [1.0, 0.0, 0.0, 1.0, 0.0, 0.0])
    return resultados


def _recortar_blanco(img: Image.Image, padding_px: int = 10, umbral: int = 248) -> Image.Image:
    """Recorta márgenes casi blancos y añade un relleno uniforme limpio."""
    rgb = img.convert("RGB")
    bg = Image.new("RGB", rgb.size, (255, 255, 255))
    diff = ImageChops.difference(rgb, bg).convert("L")
    mask = diff.point(lambda p: 255 if p > (255 - umbral) else 0)
    bbox = mask.getbbox()
    if not bbox:
        return rgb
    x0, y0, x1, y1 = bbox
    x0 = max(0, x0 - padding_px)
    y0 = max(0, y0 - padding_px)
    x1 = min(rgb.width, x1 + padding_px)
    y1 = min(rgb.height, y1 + padding_px)
    cropped = rgb.crop((x0, y0, x1, y1))
    if padding_px > 0:
        out = ImageOps.expand(cropped, border=4, fill=(255, 255, 255))
        return out
    return cropped


def _imagen_no_vacia(img: Image.Image) -> bool:
    """Comprueba que la imagen contenga trazos distintos del blanco."""
    rgb = img.convert("RGB")
    bg = Image.new("RGB", rgb.size, (255, 255, 255))
    diff = ImageChops.difference(rgb, bg).convert("L")
    extrema = diff.getextrema()
    return extrema[1] > 12


def _recortar_bbox_render(
    pil_page: Image.Image,
    page_w_pt: float,
    page_h_pt: float,
    bbox_pdf: Tuple[float, float, float, float],
    margen_pt: float = 2.0,
) -> Image.Image:
    """Recorta un bbox en coordenadas PDF (origen inferior-izquierdo) desde una
    imagen renderizada con pypdfium2 (origen superior-izquierdo)."""
    sx = pil_page.width / page_w_pt
    sy = pil_page.height / page_h_pt
    x0, y0, x1, y1 = bbox_pdf
    px0 = max(0, int((x0 - margen_pt) * sx))
    px1 = min(pil_page.width, int((x1 + margen_pt) * sx))
    py0 = max(0, int((page_h_pt - y1 - margen_pt) * sy))
    py1 = min(pil_page.height, int((page_h_pt - y0 + margen_pt) * sy))
    if px1 <= px0 or py1 <= py0:
        return pil_page.crop((0, 0, 1, 1))
    return pil_page.crop((px0, py0, px1, py1))


def _extraer_respaldos_docx(docx_path: Path) -> Tuple[Dict[str, bytes], Dict[str, bytes]]:
    """Extrae imágenes de respaldo desde `Anejo 8. Señalización_RB.docx`."""
    marcas_fb: Dict[str, bytes] = {}
    vert_fb: Dict[str, bytes] = {}
    if not docx_path.exists():
        return marcas_fb, vert_fb

    # Mapeo verificado de la plantilla base `Anejo 8. Señalización_RB.docx`
    mapa_marcas = {
        "M-4.1": "word/media/image4.png",
        "M-4.3": "word/media/image5.png",
        "M-5.2a": "word/media/image6.png",
        "M-7.3b": "word/media/image7.png",
        "M-7.2a": "word/media/image8.png",
        "M-7.8": "word/media/image9.png",
        "M-6.4": "word/media/image10.png",
        "M-6.8": "word/media/image11.png",
    }
    mapa_vert = {
        "R-2": "word/media/image12.png",
        "R-101": "word/media/image13.png",
        "R-308c": "word/media/image14.png",
        "R-308d": "word/media/image15.png",
        "S-13": "word/media/image16.png",
        "S-17a": "word/media/image17.png",
    }
    with zipfile.ZipFile(docx_path) as zf:
        nombres = set(zf.namelist())
        for cod, member in mapa_marcas.items():
            if member in nombres:
                marcas_fb[cod] = zf.read(member)
        for cod, member in mapa_vert.items():
            if member in nombres:
                vert_fb[cod] = zf.read(member)
    return marcas_fb, vert_fb


def _guardar_bytes_png(data: bytes, destino: Path) -> None:
    """Convierte bytes de imagen a PNG limpio sobre fondo blanco."""
    im = Image.open(io.BytesIO(data))
    if im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info):
        im_rgba = im.convert("RGBA")
        fondo = Image.new("RGB", im_rgba.size, (255, 255, 255))
        fondo.paste(im_rgba, mask=im_rgba.split()[-1])
        im = fondo
    else:
        im = im.convert("RGB")
    _recortar_blanco(im, padding_px=8).save(destino, "PNG", optimize=True)


# ==============================================================================
# CATÁLOGO 1: MARCAS VIALES (NORMA 8.2-IC BORRADOR MARZO 2020)
# ==============================================================================
def _especificacion_marcas_8_2_ic() -> List[Dict[str, Any]]:
    """Definición normativa completa del Anexo 1 de la Norma 8.2-IC (marzo 2020).

    Cada entrada incluye metadatos verificados contra el Anexo 1 de
    `MARCAS VIALES.pdf` (páginas PDF 94–113) y las coordenadas de página/recorte
    para extraer la figura limpia desde el PDF oficial.
    """
    def m(
        codigo: str,
        grupo: str,
        subgrupo: str,
        nombre: str,
        desc: str,
        tipo_via: str,
        anchura_m: Optional[float],
        trazo_vano: Optional[str],
        prop: Optional[float],
        sup_m2: Optional[float],
        unidad: str,
        pdf_page: Optional[int] = None,
        crop_mode: Optional[str] = None,
        crop_ref: Any = None,
        notas: Optional[str] = None,
    ) -> Dict[str, Any]:
        item: Dict[str, Any] = {
            "codigo": codigo,
            "grupo": grupo,
            "subgrupo": subgrupo,
            "nombre": nombre,
            "descripcion_normativa": desc,
            "tipo_via": tipo_via,
            "anchura_m": anchura_m,
            "trazo_vano": trazo_vano,
            "proporcion_pintada": prop,
            "superficie_unitaria_m2": sup_m2,
            "unidad_presupuesto": unidad,
            "imagen": f"catalogo_senalizacion/imagenes/marcas/{codigo}.png",
            "pdf_page": pdf_page,
            "crop_mode": crop_mode,
            "crop_ref": crop_ref,
        }
        if notas:
            item["notas"] = notas
        return item

    return [
        # --- M-1: Marcas longitudinales discontinuas (pág. PDF 94, 96) ---
        m("M-1.1", "longitudinales", "Longitudinales discontinuas",
          "Separación de carriles (autopistas y autovías)",
          "Línea longitudinal discontinua de 0,15 m de anchura para separación de carriles básicos en autopistas y autovías.",
          "Autopistas y autovías", 0.15, "5,0 m / 12,0 m", 0.294, None, "m", 94, "img_idx", 0),
        m("M-1.2", "longitudinales", "Longitudinales discontinuas",
          "Separación de carriles (multicarril y convencionales)",
          "Línea longitudinal discontinua de 0,15 m de anchura para separación de carriles básicos en carreteras multicarril y convencionales.",
          "Carreteras multicarril y convencionales", 0.15, "4,0 m / 8,5 m", 0.320, None, "m", 94, "img_idx", 1),
        m("M-1.3", "longitudinales", "Longitudinales discontinuas",
          "Separación de carriles (travesías y vías urbanas)",
          "Línea longitudinal discontinua de 0,10 m de anchura para separación de carriles básicos en travesías y vías urbanas.",
          "Travesías y vías urbanas", 0.10, "2,0 m / 5,5 m", 0.266, None, "m", 94, "img_idx", 2),
        m("M-1.4", "longitudinales", "Longitudinales discontinuas",
          "Delimitación de carriles reversibles (interurbano)",
          "Doble línea discontinua de 0,15 m de anchura para delimitación de carriles reversibles en autopistas, autovías, multicarril y convencionales.",
          "Autopistas, autovías, multicarril y convencionales", 0.15, "3,5 m / 1,5 m (doble)", 1.400, None, "m", 94, "img_idx", 3),
        m("M-1.5", "longitudinales", "Longitudinales discontinuas",
          "Delimitación de carriles reversibles (urbano)",
          "Doble línea discontinua de 0,10 m de anchura, con 2 m de trazo y 1 m de vano, para delimitación de carriles reversibles en travesías y vías urbanas.",
          "Travesías y vías urbanas", 0.10, "2,0 m / 1,0 m (doble)", 1.333, None, "m", 94, "img_idx", 4),
        m("M-1.6", "longitudinales", "Longitudinales discontinuas",
          "Separación de carriles especializados (autopistas y autovías)",
          "Línea longitudinal discontinua ancha de 0,40 m para separación de carriles o cuñas de cambio de velocidad, carriles de trenzado y carriles especializados en autopistas y autovías.",
          "Autopistas y autovías", 0.40, "1,5 m / 1,5 m", 0.500, None, "m", 94, "img_idx", 5),
        m("M-1.7", "longitudinales", "Longitudinales discontinuas",
          "Separación de carriles especializados (resto de vías)",
          "Línea longitudinal discontinua ancha de 0,30 m para separación de carriles o cuñas de cambio de velocidad, carriles de trenzado y carriles especializados en carreteras multicarril, convencionales, travesías y vías urbanas.",
          "Multicarril, convencionales, travesías y vías urbanas", 0.30, "1,5 m / 1,5 m", 0.500, None, "m", 94, "img_idx", 6),
        m("M-1.8", "longitudinales", "Longitudinales discontinuas",
          "Preaviso de bifurcaciones o confluencias",
          "Línea longitudinal discontinua ancha de 0,50 m para anunciar la proximidad de una bifurcación o confluencia de la calzada.",
          "General", 0.50, "1,0 m / 1,0 m", 0.500, None, "m", 94, "img_idx", 7),
        m("M-1.9", "longitudinales", "Longitudinales discontinuas",
          "Preaviso de marca continua (multicarril y convencionales)",
          "Línea longitudinal discontinua de 0,15 m de anchura, con 3,50 m de trazo y 1,50 m de vano, para preaviso de marca continua en el eje de la calzada u otras circunstancias.",
          "Carreteras multicarril y convencionales", 0.15, "3,5 m / 1,5 m", 0.700, None, "m", 94, "img_idx", 8),
        m("M-1.10", "longitudinales", "Longitudinales discontinuas",
          "Preaviso de marca continua (travesías y vías urbanas)",
          "Línea longitudinal discontinua de 0,10 m de anchura para preaviso de marca continua en el eje de la calzada u otras circunstancias en travesías y vías urbanas.",
          "Travesías y vías urbanas", 0.10, "2,0 m / 1,0 m", 0.666, None, "m", 94, "img_idx", 9),
        m("M-1.11", "longitudinales", "Longitudinales discontinuas",
          "Código no recogido en borrador 8.2-IC marzo 2020",
          "Código omitido en el Anexo 1 del borrador de la Norma 8.2-IC (marzo 2020), que pasa de M-1.10 a M-1.12. Verificar si procede de versión previa (Orden 16/07/1987).",
          "No definido en Anexo 1 (marzo 2020)", None, None, None, None, "m", None, None, None,
          "No figura en el Anexo 1 de MARCAS VIALES.pdf (marzo 2020)."),
        m("M-1.12", "longitudinales", "Guía en intersección",
          "Interrupción de marca continua y guía en intersección",
          "Línea longitudinal discontinua de igual anchura que la línea que interrumpe, empleada para guiar la trayectoria de los vehículos en intersecciones o interrumpir una marca continua.",
          "General", None, "1,0 m / 1,0 m (o guía)", None, None, "m", 96, "img_idx", 0),
        m("M-1.13", "longitudinales", "Separación sin regulación del adelantamiento",
          "Indicación del eje de la calzada (características reducidas)",
          "Línea longitudinal discontinua de 0,15 m de anchura para indicar el eje de la calzada en carreteras convencionales de características geométricas reducidas, sin regulación del adelantamiento.",
          "Carreteras convencionales", 0.15, "1,0 m / 6,7 m", 0.130, None, "m", 96, "img_idx", 5),

        # --- M-2: Marcas longitudinales continuas (pág. PDF 95, 96) ---
        m("M-2.1", "longitudinales", "Longitudinales continuas",
          "Separación de carriles (interurbano)",
          "Línea longitudinal continua de 0,15 m de anchura para separación de carriles en autopistas, autovías, carreteras multicarril y convencionales.",
          "Autopistas, autovías, multicarril y convencionales", 0.15, "Continua", 1.0, None, "m", 95, "img_idx", 0),
        m("M-2.2", "longitudinales", "Longitudinales continuas",
          "Separación de carriles (travesías y vías urbanas)",
          "Línea longitudinal continua de 0,10 m de anchura para separación de carriles en travesías y vías urbanas.",
          "Travesías y vías urbanas", 0.10, "Continua", 1.0, None, "m", 95, "img_idx", 1),
        m("M-2.3a", "longitudinales", "Longitudinales continuas",
          "Doble línea continua de separación de sentidos (interurbano)",
          "Doble línea longitudinal continua de 0,15 m de anchura para separación de sentidos en calzada única de tres o más carriles y en túneles.",
          "Carreteras multicarril y convencionales", 0.15, "Doble continua", 2.0, None, "m", 95, "img_idx", 2),
        m("M-2.3b", "longitudinales", "Longitudinales continuas",
          "Doble línea continua de separación de sentidos (urbano)",
          "Doble línea longitudinal continua de 0,10 m de anchura para separación de sentidos en calzada única de tres o más carriles y en túneles urbanos.",
          "Travesías y vías urbanas", 0.10, "Doble continua", 2.0, None, "m", 95, "img_idx", 3),
        m("M-2.4a", "longitudinales", "Longitudinales continuas",
          "Separación de carriles especializados (autopistas y autovías)",
          "Línea longitudinal continua ancha de 0,40 m para separación de carriles o cuñas de cambio de velocidad, carriles de trenzado y carriles especializados en autopistas y autovías.",
          "Autopistas y autovías", 0.40, "Continua", 1.0, None, "m", 95, "img_idx", 4),
        m("M-2.4b", "longitudinales", "Longitudinales continuas",
          "Separación de carriles especializados (resto de vías)",
          "Línea longitudinal continua ancha de 0,30 m para separación de carriles o cuñas de cambio de velocidad, carriles de trenzado y carriles especializados en carreteras multicarril, convencionales, travesías y vías urbanas.",
          "Multicarril, convencionales, travesías y vías urbanas", 0.30, "Continua", 1.0, None, "m", 95, "img_idx", 5),
        m("M-2.5", "longitudinales", "Líneas de borde de calzada",
          "Borde de calzada (autopistas y autovías)",
          "Línea longitudinal continua de 0,20 m de anchura para delimitación de los bordes exteriores de la calzada en autopistas y autovías.",
          "Autopistas y autovías", 0.20, "Continua", 1.0, None, "m", 96, "img_idx", 1),
        m("M-2.6", "longitudinales", "Líneas de borde de calzada",
          "Borde de calzada (multicarril y convencionales)",
          "Línea longitudinal continua de 0,15 m de anchura para delimitación de los bordes exteriores de la calzada en carreteras multicarril y convencionales.",
          "Carreteras multicarril y convencionales", 0.15, "Continua", 1.0, None, "m", 96, "img_idx", 2),
        m("M-2.7", "longitudinales", "Líneas de borde de calzada",
          "Borde de calzada (vías urbanas)",
          "Línea longitudinal continua de 0,10 m de anchura para delimitación de los bordes de la calzada en vías urbanas.",
          "Vías urbanas", 0.10, "Continua", 1.0, None, "m", 96, "img_idx", 3),
        m("M-2.8", "longitudinales", "Líneas de borde / bifurcaciones",
          "Línea de borde de calzada (travesías) / bifurcaciones",
          "Línea longitudinal de 0,15 m (discontinua, proporción 0,333) para delimitación de bordes de calzada en travesías. Nota: en el borrador Anexo 1 (marzo 2020) el código M-2.8 aparece duplicado también para la línea continua de 0,50 m en separación de calzadas en bifurcaciones y confluencias.",
          "Travesías (y bifurcaciones según pág. 3 Anexo 1)", 0.15, "Discontinua (0,333) / Continua 0,50 m", 0.333, None, "m", 96, "img_idx", 4,
          "Código duplicado en borrador Anexo 1 (marzo 2020): pág. 3 (0,50 m bifurcaciones) y pág. 4 (0,15 m travesías)."),

        # --- M-3: Continuas adosadas a discontinuas (pág. PDF 95) ---
        m("M-3.1", "longitudinales", "Continuas adosadas a discontinuas",
          "Ordenación de cambio de carril (autopistas y autovías)",
          "Marca longitudinal continua de 0,15 m adosada a discontinua para separación de carriles en el mismo sentido y ordenación del cambio de carril en autopistas y autovías.",
          "Autopistas y autovías", 0.15, "Continua + 5,0/12,0 m", 1.294, None, "m", 95, "img_idx", 7),
        m("M-3.2", "longitudinales", "Continuas adosadas a discontinuas",
          "Ordenación de adelantamiento / cambio de carril (interurbano)",
          "Marca longitudinal continua de 0,15 m adosada a discontinua para separación de sentidos y prohibición del adelantamiento desde el carril contiguo a la continua en carreteras multicarril y convencionales.",
          "Carreteras multicarril y convencionales", 0.15, "Continua + 4,0/8,5 m", 1.320, None, "m", 95, "img_idx", 8),
        m("M-3.3", "longitudinales", "Continuas adosadas a discontinuas",
          "Ordenación de adelantamiento / cambio de carril (urbano)",
          "Marca longitudinal continua de 0,10 m adosada a discontinua para separación de sentidos y prohibición del adelantamiento desde el carril contiguo a la continua en travesías y vías urbanas.",
          "Travesías y vías urbanas", 0.10, "Continua + 2,0/5,5 m", 1.266, None, "m", 95, "img_idx", 9),

        # --- M-4: Marcas transversales (pág. PDF 97) ---
        m("M-4.1", "transversales", "Marcas transversales",
          "Línea de detención",
          "Línea transversal continua blanca de 0,40 m de anchura que indica el lugar donde los vehículos deben detenerse obligatoriamente (ante señal R-2, semáforo o paso a nivel).",
          "General", 0.40, "Continua", 1.0, None, "m", 97, "img_idx", 0),
        m("M-4.2", "transversales", "Marcas transversales",
          "Línea de CEDA EL PASO",
          "Línea transversal discontinua blanca de 0,40 m de anchura que indica el lugar que ningún vehículo debe rebasar cuando tenga que ceder el paso en cumplimiento de una señal R-1.",
          "General", 0.40, "0,50 m / 0,25 m", 0.666, None, "m", 97, "img_idx", 1),
        m("M-4.3", "transversales", "Marcas transversales",
          "Paso para peatones",
          "Serie de bandas blancas paralelas al eje de la calzada de 0,50 m de anchura separadas entre sí 0,50 m, que indican una zona en la que los conductores deben dejar paso a los peatones.",
          "General", 0.50, "Bandas 0,50 m / vano 0,50 m", 0.500, None, "m2", 97, "img_idx", 2),
        m("M-4.4", "transversales", "Marcas transversales",
          "Paso para ciclistas",
          "Marca transversal formada por dos líneas discontinuas paralelas con cuadrados blancos de 0,50 m de lado separados 0,50 m, que indica una zona en la que los conductores deben dejar paso a los ciclistas.",
          "General", 0.50, "Cuadrados 0,50 m / vano 0,50 m", 0.500, None, "m2", 97, "img_idx", 3),

        # --- M-5.1a..g: Flechas selección de carril interurbanas (pág. PDF 98) ---
        m("M-5.1a", "flechas", "Flechas de selección de carriles (interurbanas)",
          "Flecha de frente (interurbana)",
          "Flecha de sentido o selección de carril que indica el movimiento de frente en autopistas, autovías, carreteras multicarril y convencionales.",
          "Autopistas, autovías, multicarril y convencionales", None, None, None, 1.800, "ud", 98, "img_idx", 0),
        m("M-5.1b", "flechas", "Flechas de selección de carriles (interurbanas)",
          "Flecha a la derecha (interurbana)",
          "Flecha de sentido o selección de carril que indica el movimiento a la derecha en autopistas, autovías, carreteras multicarril y convencionales.",
          "Autopistas, autovías, multicarril y convencionales", None, None, None, 2.328, "ud", 98, "img_idx", 1),
        m("M-5.1c", "flechas", "Flechas de selección de carriles (interurbanas)",
          "Flecha a la izquierda (interurbana)",
          "Flecha de sentido o selección de carril que indica el movimiento a la izquierda en autopistas, autovías, carreteras multicarril y convencionales.",
          "Autopistas, autovías, multicarril y convencionales", None, None, None, 2.328, "ud", 98, "img_idx", 2),
        m("M-5.1d", "flechas", "Flechas de selección de carriles (interurbanas)",
          "Flecha de frente o a la derecha (interurbana)",
          "Flecha de sentido o selección de carril que indica el movimiento de frente o a la derecha en autopistas, autovías, carreteras multicarril y convencionales.",
          "Autopistas, autovías, multicarril y convencionales", None, None, None, 3.300, "ud", 98, "img_idx", 3),
        m("M-5.1e", "flechas", "Flechas de selección de carriles (interurbanas)",
          "Flecha de frente o a la izquierda (interurbana)",
          "Flecha de sentido o selección de carril que indica el movimiento de frente o a la izquierda en autopistas, autovías, carreteras multicarril y convencionales.",
          "Autopistas, autovías, multicarril y convencionales", None, None, None, 3.300, "ud", 98, "img_idx", 4),
        m("M-5.1f", "flechas", "Flechas de selección de carriles (interurbanas)",
          "Flecha a la derecha o a la izquierda (interurbana)",
          "Flecha de sentido o selección de carril que indica el movimiento a la derecha o a la izquierda en autopistas, autovías, carreteras multicarril y convencionales.",
          "Autopistas, autovías, multicarril y convencionales", None, None, None, 3.834, "ud", 98, "img_idx", 5),
        m("M-5.1g", "flechas", "Flechas de selección de carriles (interurbanas)",
          "Flecha triple: frente, derecha o izquierda (interurbana)",
          "Flecha de sentido o selección de carril que indica el movimiento de frente, a la derecha o a la izquierda en autopistas, autovías, carreteras multicarril y convencionales.",
          "Autopistas, autovías, multicarril y convencionales", None, None, None, 4.800, "ud", 98, "img_idx", 6),

        # --- M-5.2a..g: Flechas selección de carril urbanas (pág. PDF 99) ---
        m("M-5.2a", "flechas", "Flechas de selección de carriles (travesías y urbanas)",
          "Flecha de frente (urbana)",
          "Flecha de sentido o selección de carril que indica el movimiento de frente en travesías y vías urbanas.",
          "Travesías y vías urbanas", None, None, None, 1.200, "ud", 99, "img_idx", 0),
        m("M-5.2b", "flechas", "Flechas de selección de carriles (travesías y urbanas)",
          "Flecha a la derecha (urbana)",
          "Flecha de sentido o selección de carril que indica el movimiento a la derecha en travesías y vías urbanas.",
          "Travesías y vías urbanas", None, None, None, 1.504, "ud", 99, "img_idx", 1),
        m("M-5.2c", "flechas", "Flechas de selección de carriles (travesías y urbanas)",
          "Flecha a la izquierda (urbana)",
          "Flecha de sentido o selección de carril que indica el movimiento a la izquierda en travesías y vías urbanas.",
          "Travesías y vías urbanas", None, None, None, 1.504, "ud", 99, "img_idx", 2),
        m("M-5.2d", "flechas", "Flechas de selección de carriles (travesías y urbanas)",
          "Flecha de frente o a la derecha (urbana)",
          "Flecha de sentido o selección de carril que indica el movimiento de frente o a la derecha en travesías y vías urbanas.",
          "Travesías y vías urbanas", None, None, None, 2.175, "ud", 99, "img_idx", 3),
        m("M-5.2e", "flechas", "Flechas de selección de carriles (travesías y urbanas)",
          "Flecha de frente o a la izquierda (urbana)",
          "Flecha de sentido o selección de carril que indica el movimiento de frente o a la izquierda en travesías y vías urbanas.",
          "Travesías y vías urbanas", None, None, None, 2.175, "ud", 99, "img_idx", 4),
        m("M-5.2f", "flechas", "Flechas de selección de carriles (travesías y urbanas)",
          "Flecha a la derecha o a la izquierda (urbana)",
          "Flecha de sentido o selección de carril que indica el movimiento a la derecha o a la izquierda en travesías y vías urbanas.",
          "Travesías y vías urbanas", None, None, None, 2.574, "ud", 99, "img_idx", 5),
        m("M-5.2g", "flechas", "Flechas de selección de carriles (travesías y urbanas)",
          "Flecha triple: frente, derecha o izquierda (urbana)",
          "Flecha de sentido o selección de carril que indica el movimiento de frente, a la derecha o a la izquierda en travesías y vías urbanas.",
          "Travesías y vías urbanas", None, None, None, 3.150, "ud", 99, "img_idx", 6),

        # --- M-5.4a..b, M-5.5, M-5.6 (pág. PDF 100) ---
        m("M-5.4a", "flechas", "Flechas de fin de carril",
          "Flecha de pérdida de carril por la izquierda",
          "Flecha de fin de carril que indica la pérdida de carril por la izquierda, debiendo incorporarse al carril contiguo derecho.",
          "General", None, None, None, 3.191, "ud", 100, "img_idx", 0),
        m("M-5.4b", "flechas", "Flechas de fin de carril",
          "Flecha de pérdida de carril por la derecha",
          "Flecha de fin de carril que indica la pérdida de carril por la derecha, debiendo incorporarse al carril contiguo izquierdo.",
          "General", None, None, None, 3.191, "ud", 100, "img_idx", 1),
        m("M-5.5", "flechas", "Flechas de retorno",
          "Flecha de retorno (carreteras convencionales)",
          "Flecha de retorno que indica que se debe desistir de iniciar el adelantamiento o finalizarlo en caso de haberse iniciado, en carreteras convencionales.",
          "Carreteras convencionales", None, None, None, 1.095, "ud", 100, "img_idx", 2),
        m("M-5.6", "flechas", "Flechas de retorno",
          "Flecha de retorno (travesías y vías urbanas)",
          "Flecha de retorno que indica que se debe desistir de iniciar el adelantamiento o finalizarlo en caso de haberse iniciado, en travesías y vías urbanas.",
          "Travesías y vías urbanas", None, None, None, 0.541, "ud", 100, "img_idx", 3),

        # --- M-5.7a..f: Glorietas (pág. PDF 101, 102) ---
        m("M-5.7a", "flechas", "Flechas en accesos a glorietas",
          "Acceso glorieta: salidas derecha",
          "Indica que desde el carril de acceso donde está pintada se podrá acceder a las salidas de la zona derecha de la glorieta.",
          "Multicarril, convencionales, travesías y vías urbanas", None, None, None, 0.895, "ud", 101, "img_idx", 0),
        m("M-5.7b", "flechas", "Flechas en accesos a glorietas",
          "Acceso glorieta: salidas izquierda",
          "Indica que desde el carril de acceso donde está pintada se podrá acceder a las salidas de la zona izquierda de la glorieta.",
          "Multicarril, convencionales, travesías y vías urbanas", None, None, None, 1.181, "ud", 101, "img_idx", 1),
        m("M-5.7c", "flechas", "Flechas en accesos a glorietas",
          "Acceso glorieta: frente y derecha",
          "Indica que desde el carril de acceso donde está pintada se podrá acceder a la salida de frente y a las de la zona derecha de la glorieta.",
          "Multicarril, convencionales, travesías y vías urbanas", None, None, None, 1.634, "ud", 101, "img_idx", 2),
        m("M-5.7d", "flechas", "Flechas en accesos a glorietas",
          "Acceso glorieta: frente e izquierda",
          "Indica que desde el carril de acceso donde está pintada se podrá acceder a la salida de frente y a las de la zona izquierda de la glorieta.",
          "Multicarril, convencionales, travesías y vías urbanas", None, None, None, 1.400, "ud", 102, "img_idx", 0),
        m("M-5.7e", "flechas", "Flechas en accesos a glorietas",
          "Acceso glorieta: derecha e izquierda",
          "Indica que desde el carril de acceso donde está pintada se podrá acceder a las salidas de la zona derecha e izquierda de la glorieta.",
          "Multicarril, convencionales, travesías y vías urbanas", None, None, None, 1.634, "ud", 102, "img_idx", 1),
        m("M-5.7f", "flechas", "Flechas en accesos a glorietas",
          "Acceso glorieta: todas las salidas",
          "Indica que desde el carril de acceso donde está pintada se podrá acceder a cualquiera de las salidas de la glorieta.",
          "Multicarril, convencionales, travesías y vías urbanas", None, None, None, 1.770, "ud", 102, "img_idx", 2),

        # --- M-5.8, M-5.9: Miniglorietas (pág. PDF 103) ---
        m("M-5.8", "flechas", "Flechas en miniglorietas",
          "Sentido giratorio en miniglorieta (isleta 2,5–4 m)",
          "Indicación del sentido de circulación giratoria dentro de una miniglorieta con isleta central de diámetro comprendido entre 2,5 y 4 m.",
          "Travesías y vías urbanas", None, None, None, 1.584, "ud", 103, "img_idx", 0),
        m("M-5.9", "flechas", "Flechas en miniglorietas",
          "Sentido giratorio en miniglorieta (isleta < 2,5 m)",
          "Indicación del sentido de circulación giratoria dentro de una miniglorieta con isleta central de diámetro menor de 2,5 m.",
          "Travesías y vías urbanas", None, None, None, 0.732, "ud", 103, "img_idx", 1),

        # --- M-6: Inscripciones (pág. PDF 104, 105, 106) ---
        m("M-6.1", "inscripciones", "De carril o zona reservada",
          "Inscripción de carril reservado BUS/TAXI (interurbano)",
          "Indicación de que un carril o zona está reservado temporal o permanentemente para determinados vehículos (BUS, TAXI) en autopistas, autovías, multicarril y convencionales.",
          "Autopistas, autovías, multicarril y convencionales", None, None, None, 2.750, "ud", 104, "img_idx", 0),
        m("M-6.2", "inscripciones", "De carril o zona reservada",
          "Inscripción de carril reservado BUS/TAXI (urbano)",
          "Indicación de que un carril o zona está reservado temporal o permanentemente para determinados vehículos (BUS, TAXI) en travesías y vías urbanas.",
          "Travesías y vías urbanas", None, None, None, 1.050, "ud", 104, "img_idx", 1),
        m("M-6.3", "inscripciones", "Señales horizontales",
          "Inscripción STOP (carreteras convencionales)",
          "Indicación al conductor de la obligación de detener su vehículo ante la línea de detención (M-4.1) y ceder el paso en carreteras convencionales.",
          "Carreteras convencionales", None, None, None, 3.180, "ud", 104, "img_idx", 2),
        m("M-6.4", "inscripciones", "Señales horizontales",
          "Inscripción STOP (travesías y vías urbanas)",
          "Indicación al conductor de la obligación de detener su vehículo ante una línea de detención (M-4.1) inmediatamente antes de la calzada a la que se aproxima y ceder el paso, en travesías y vías urbanas.",
          "Travesías y vías urbanas", None, None, None, 1.230, "ud", 104, "img_idx", 3),
        m("M-6.5", "inscripciones", "Señales horizontales",
          "Triángulo de CEDA EL PASO",
          "Indicación al conductor de la obligación de ceder el paso a los vehículos que circulen por la calzada a la que se aproxima, deteniéndose si es preciso ante la línea de CEDA EL PASO (M-4.2).",
          "Multicarril, convencionales, travesías y vías urbanas", None, None, None, 1.434, "ud", 104, "img_idx", 4),
        m("M-6.6", "inscripciones", "Señales horizontales",
          "Velocidad máxima permitida (interurbano)",
          "Indicación horizontal de la velocidad máxima permitida expresada en km/h en autopistas, autovías, carreteras multicarril y convencionales. Superficie variable según dígitos.",
          "Autopistas, autovías, multicarril y convencionales", None, None, None, None, "ud", 105, "img_idx", 0),
        m("M-6.7", "inscripciones", "Señales horizontales",
          "Velocidad máxima permitida (travesías y vías urbanas)",
          "Indicación horizontal de la velocidad máxima permitida expresada en km/h en travesías y vías urbanas. Superficie variable según dígitos.",
          "Travesías y vías urbanas", None, None, None, None, "ud", 105, "img_idx", 1),
        m("M-6.8", "inscripciones", "Señales horizontales",
          "Zona reservada para personas con movilidad reducida (PMR)",
          "Símbolo horizontal que indica zonas o plazas de estacionamiento reservadas o con prioridad para personas con movilidad reducida.",
          "General", None, None, None, 0.287, "ud", 105, "img_idx", 2),
        m("M-6.9", "inscripciones", "Señales horizontales",
          "Zona reservada o prioridad para peatones",
          "Símbolo horizontal que indica zonas reservadas o con prioridad para peatones.",
          "General", None, None, None, 0.510, "ud", 105, "img_idx", 3),
        m("M-6.10a", "inscripciones", "Señales horizontales",
          "Zona reservada o prioridad para ciclistas (grande)",
          "Símbolo horizontal de ciclista (tamaño grande) que indica carriles o zonas reservadas o con prioridad para ciclistas.",
          "General", None, None, None, 0.743, "ud", 105, "img_idx", 4),
        m("M-6.10b", "inscripciones", "Señales horizontales",
          "Zona reservada o prioridad para ciclistas (pequeño)",
          "Símbolo horizontal de ciclista (tamaño pequeño) que indica carriles o zonas reservadas o con prioridad para ciclistas.",
          "General", None, None, None, 0.189, "ud", 105, "img_idx", 5),
        m("M-6.11", "inscripciones", "Señales horizontales",
          "Zona reservada o prioridad para peatones (variante)",
          "Símbolo horizontal alternativo que indica zonas reservadas o con prioridad para peatones.",
          "General", None, None, None, 0.504, "ud", 106, "pdf_rect", (350, 560, 480, 710)),
        m("M-6.12", "inscripciones", "Inscripciones de orientación y emergencia",
          "Punto kilométrico para salvamento aéreo",
          "Inscripción sobre calzada que indica el punto kilométrico de la carretera a los equipos de salvamento aéreo.",
          "Autopistas, autovías, multicarril y convencionales", None, None, None, None, "ud", 106, "pdf_rect", (350, 405, 515, 550)),
        m("M-6.13", "inscripciones", "Inscripciones de orientación",
          "Inscripción de orientación / destino (interurbano)",
          "Inscripción de lugares o códigos de vía que se pueden alcanzar siguiendo el carril donde está situada, en autopistas, autovías, multicarril y convencionales.",
          "Autopistas, autovías, multicarril y convencionales", None, None, None, None, "ud", 106, "pdf_rect", (345, 215, 520, 390)),
        m("M-6.14", "inscripciones", "Inscripciones de orientación",
          "Inscripción de orientación / destino (urbano)",
          "Inscripción de lugares o códigos que se pueden alcanzar siguiendo el carril donde está situada, en travesías y vías urbanas.",
          "Travesías y vías urbanas", None, None, None, None, "ud", 106, "pdf_rect", (345, 115, 520, 210)),

        # --- M-7.1..M-7.2: Cebreados (pág. PDF 107) ---
        m("M-7.1a", "cebreados", "Líneas paralelas oblicuas (cebreado)",
          "Cebreado entre carriles de doble sentido (interurbano)",
          "Franjas paralelas oblicuas de 1,00 m de anchura para incrementar la visibilidad de la zona del pavimento excluida a la circulación entre carriles de doble sentido.",
          "Autopistas, autovías, multicarril y convencionales", 1.00, "Franjas oblicuas", None, None, "m2", 107, "img_idx", 0),
        m("M-7.2a", "cebreados", "Líneas paralelas oblicuas (cebreado)",
          "Cebreado entre carriles de doble sentido (urbano)",
          "Franjas paralelas oblicuas de 0,40 m de anchura, enmarcadas por línea continua, que indican una zona del pavimento excluida a la circulación entre carriles de doble sentido en travesías y vías urbanas.",
          "Travesías y vías urbanas", 0.40, "Franjas oblicuas", None, None, "m2", 107, "img_idx", 1),
        m("M-7.1b", "cebreados", "Líneas paralelas oblicuas (cebreado)",
          "Cebreado en divergencia o convergencia (interurbano)",
          "Franjas paralelas oblicuas de 1,00 m de anchura en zonas excluidas a la circulación entre carriles de sentido único divergente o convergente.",
          "Autopistas, autovías, multicarril y convencionales", 1.00, "Franjas oblicuas", None, None, "m2", 107, "img_idx", 2),
        m("M-7.2b", "cebreados", "Líneas paralelas oblicuas (cebreado)",
          "Cebreado en divergencia o convergencia (urbano)",
          "Franjas paralelas oblicuas de 0,40 m de anchura en zonas excluidas a la circulación entre carriles de sentido único divergente o convergente en travesías y vías urbanas.",
          "Travesías y vías urbanas", 0.40, "Franjas oblicuas", None, None, "m2", 107, "img_idx", 4),

        # --- M-7.3..M-7.12: Otras marcas (pág. PDF 108–113) ---
        # --- M-7.3..M-7.12: Otras marcas (pág. PDF 68 y 108–113) ---
        m("M-7.3a", "otras", "Delimitación de estacionamiento",
          "Estacionamiento en línea sin delimitación de plazas",
          "Línea blanca longitudinal (continua o discontinua de 0,10 a 0,15 m) para delimitar la zona de estacionamiento en línea sin separar plazas individuales en travesías y vías urbanas.",
          "Travesías y vías urbanas", 0.10, "Continua / discontinua", None, None, "m", 68, "pdf_rect", (90, 565, 495, 705)),
        m("M-7.3b", "otras", "Delimitación de estacionamiento",
          "Estacionamiento en línea con delimitación de plazas",
          "Marca blanca discontinua/continua de 0,10 m de anchura para delimitación de la zona y de cada una de las plazas en las que se permite el estacionamiento en línea.",
          "Travesías y vías urbanas", 0.10, "Delimitación de plazas", None, None, "m", 68, "pdf_rect", (90, 200, 495, 505)),
        m("M-7.4", "otras", "Delimitación de estacionamiento",
          "Estacionamiento en batería (recta u oblicua)",
          "Marcas blancas de 0,10 a 0,15 m de anchura para delimitación de plazas de estacionamiento en batería recta u oblicua en travesías y vías urbanas.",
          "Travesías y vías urbanas", 0.10, "Delimitación de plazas", None, None, "m", 108, "img_idx", 0),
        m("M-7.5", "otras", "De paso a nivel",
          "Marca de paso a nivel",
          "Inscripción en aspa con letras P y N para indicar la proximidad de un paso a nivel.",
          "General", None, None, None, 0.510, "ud", 111, "pdf_rect", (300, 560, 520, 725)),
        m("M-7.6", "otras", "De comienzo de carril reservado",
          "Marca de comienzo de carril reservado",
          "Línea inclinada de comienzo de carril reservado a determinados vehículos (autobuses, taxis, etc.), con anchura de 0,15 m y longitud en función de la velocidad.",
          "General", 0.15, "Transición diagonal", None, None, "m", 111, "pdf_rect", (275, 250, 545, 495)),
        m("M-7.7", "otras", "Prohibición de parada o estacionamiento",
          "Línea amarilla discontinua de estacionamiento prohibido",
          "Línea amarilla discontinua pintada en el bordillo o junto a él para indicar la prohibición del estacionamiento en el lado de la calzada donde está situada.",
          "General", 0.15, "Discontinua amarilla", None, None, "m", 112, "pdf_rect", (295, 535, 550, 720)),
        m("M-7.8", "otras", "Prohibición de parada o estacionamiento",
          "Línea amarilla continua de prohibición de parada y estacionamiento",
          "Línea longitudinal continua amarilla junto al bordillo o sobre él para indicar la prohibición de la parada y, por tanto, también del estacionamiento.",
          "General", 0.15, "Continua amarilla", 1.0, None, "m", 112, "pdf_rect", (295, 360, 550, 525)),
        m("M-7.9", "otras", "Prohibición de parada o estacionamiento",
          "Línea amarilla en zig-zag (zona reservada)",
          "Línea amarilla en zig-zag que indica un lugar de la calzada donde el estacionamiento está prohibido a los vehículos en general por estar reservado a uso especial (autobuses, carga y descarga).",
          "General", 0.15, "Zig-zag amarillo", None, None, "m", 112, "pdf_rect", (295, 110, 550, 355)),
        m("M-7.10", "otras", "Cuadrícula de marcas amarillas",
          "Cuadrícula de líneas amarillas entrecruzadas",
          "Conjunto de líneas amarillas entrecruzadas que recuerda la prohibición de penetrar en una intersección si la circulación impide abandonarla sin obstruir el tráfico transversal.",
          "General", 0.15, "Cuadrícula amarilla", None, None, "m2", 113, "img_idx", 0),
        m("M-7.11", "otras", "De acceso a lecho de frenado",
          "Damero blanco y rojo de acceso a lecho de frenado",
          "Marca en damero de cuadros blancos y rojos que indica el inicio de una zona de frenado de emergencia y prohíbe su parada, estacionamiento u otro uso.",
          "Autopistas, autovías y carreteras convencionales", None, "Damero 0,90 m", None, None, "m2", 113, "img_idx", 1),
        m("M-7.12", "otras", "Separación mínima de seguridad",
          "Galerones de separación mínima de seguridad",
          "Marcas en forma de galón o referencia longitudinal para facilitar el mantenimiento de la distancia mínima de seguridad en túneles, secciones especiales y tramos con riesgo de alcance.",
          "Túneles y secciones especiales", None, "Galerones", None, None, "ud", 113, "img_idx", 2),
    ]


def construir_catalogo_marcas(
    pdf_marcas: Path,
    docx_respaldo: Path,
    verbose: bool = True,
) -> Dict[str, Any]:
    """Extrae imágenes del Anexo 1 de `MARCAS VIALES.pdf` y genera el JSON."""
    DIR_IMG_MARCAS.mkdir(parents=True, exist_ok=True)
    marcas_fb, _ = _extraer_respaldos_docx(docx_respaldo)

    specs = _especificacion_marcas_8_2_ic()
    reader = PdfReader(str(pdf_marcas))
    pdf_doc = pdfium.PdfDocument(str(pdf_marcas))

    paginas_cache_img: Dict[int, Image.Image] = {}
    paginas_cache_bboxes: Dict[int, List[Dict[str, Any]]] = {}

    def _get_page(pno: int) -> Tuple[Image.Image, float, float, List[Dict[str, Any]]]:
        p_idx = pno - 1
        p_obj = reader.pages[p_idx]
        pw = float(p_obj.mediabox.width)
        ph = float(p_obj.mediabox.height)
        if pno not in paginas_cache_img:
            render = pdf_doc[p_idx].render(scale=3.0)
            paginas_cache_img[pno] = render.to_pil().convert("RGB")
            bboxes = _extraer_bboxes_imagenes(p_obj, reader)
            # Ordenar de arriba a abajo, y de izquierda a derecha en la misma fila
            bboxes.sort(key=lambda b: (-round(b["yc"] / 45.0), b["xc"]))
            paginas_cache_bboxes[pno] = bboxes
        return paginas_cache_img[pno], pw, ph, paginas_cache_bboxes[pno]

    catalogo: Dict[str, Any] = {}
    imagenes_ok = 0
    imagenes_fb = 0
    imagenes_faltantes: List[str] = []

    for item in specs:
        cod = item["codigo"]
        pno = item.pop("pdf_page", None)
        mode = item.pop("crop_mode", None)
        ref = item.pop("crop_ref", None)
        destino = DIR_IMG_MARCAS / f"{cod}.png"
        extraida = False

        if pno and mode:
            pil_page, pw, ph, bboxes = _get_page(pno)
            crop_img: Optional[Image.Image] = None
            if mode == "img_idx" and isinstance(ref, int) and ref < len(bboxes):
                crop_img = _recortar_bbox_render(pil_page, pw, ph, bboxes[ref]["bbox"], margen_pt=0.0)
            elif mode == "pdf_rect" and isinstance(ref, tuple):
                crop_img = _recortar_bbox_render(pil_page, pw, ph, ref, margen_pt=0.0)

            if crop_img is not None and _imagen_no_vacia(crop_img):
                _recortar_blanco(crop_img, padding_px=8).save(destino, "PNG", optimize=True)
                extraida = True
                imagenes_ok += 1

        if not extraida and cod in marcas_fb:
            _guardar_bytes_png(marcas_fb[cod], destino)
            item["imagen_origen"] = "respaldo_docx"
            imagenes_fb += 1
        elif extraida:
            item["imagen_origen"] = f"MARCAS VIALES.pdf (pág. {pno})"
        else:
            item["imagen"] = None
            item["imagen_origen"] = None
            imagenes_faltantes.append(cod)

        catalogo[cod] = item

    salida = {
        "metadatos": {
            "titulo": "Catálogo de Marcas Viales — Borrador Norma 8.2-IC (marzo 2020)",
            "fuente": pdf_marcas.name,
            "anexo": "Anexo 1 — Catálogo de Marcas Viales (págs. PDF 94–113)",
            "total_codigos": len(catalogo),
            "imagenes_pdf": imagenes_ok,
            "imagenes_respaldo_docx": imagenes_fb,
            "imagenes_faltantes": imagenes_faltantes,
        },
        "marcas": catalogo,
    }
    JSON_MARCAS.write_text(json.dumps(salida, ensure_ascii=False, indent=2), encoding="utf-8")
    if verbose:
        print(
            f"[Marcas 8.2-IC] {len(catalogo)} códigos guardados en {JSON_MARCAS.name} "
            f"(PNG PDF: {imagenes_ok}, respaldo DOCX: {imagenes_fb}, sin imagen: {len(imagenes_faltantes)})"
        )
    return salida


# ==============================================================================
# CATÁLOGO 2: SEÑALIZACIÓN VERTICAL (RD 465/2025 + NORMA 8.1-IC)
# ==============================================================================
def _parametros_normativos_8_1_ic() -> Dict[str, Any]:
    """Parámetros reglamentarios extraídos de `norma81ic.pdf` y RD 465/2025 Tomo II."""
    return {
        "fuentes": [
            "Norma 8.1-IC Señalización vertical (Orden FOM/534/2014 y Orden FOM/15/2017)",
            "Real Decreto 465/2025, de 10 de junio (BOE-A-2025-12199), Anexo I Tomo II",
            "Orden TMA/851/2021 (condiciones básicas de accesibilidad en espacios públicos urbanizados)",
        ],
        "tipos_via": {
            "urbano": {
                "etiqueta": "Vía urbana (sin arcén, con acera)",
                "asimilacion_8_1_ic": "Carretera convencional sin arcén / vías urbanas (fig. 165 y RD 465/2025 Tomo II)",
                "dimensiones_mm": {
                    "triangular": "900 (lado)",
                    "circular": "600 (diámetro)",
                    "octogonal": "600 (diámetro inscrito)",
                    "cuadrada": "600 × 600",
                    "rectangular": "600 × 900",
                },
                "dimensiones_texto_34": {
                    "P": "Señales tipo «P»: 900 mm de lado.",
                    "R": "Señales tipo «R»: 600 mm de diámetro (R-2 STOP: 600 mm de diámetro inscrito).",
                    "S": "Señales tipo «S»: 600 × 600 mm (rectangulares: 600 × 900 mm).",
                },
                "altura_libre_m": "2,20 m mínimo entre borde inferior de la señal y acera (Orden TMA/851/2021, de 23 de julio)",
                "distancia_lateral_m": "0,50 m mínimo al bordillo y 0,50 m a mobiliario urbano; anchura libre peatonal ≥ 1,80 m",
                "retrorreflexion": {
                    "senales_fijas": "RA2",
                    "carteles": "RA2",
                    "paneles_complementarios": "RA2 (misma clase que la señal acompañada)",
                    "nota_ra3": "En viario urbano se adopta RA2 para señales de contenido fijo, carteles y paneles complementarios en coherencia con el anejo base y el PPTP; en entornos complejos, intersecciones o glorietas podrá valorarse RA3-ZC (Tabla 1, apdo. 2.6 de 8.1-IC).",
                },
            },
            "travesia": {
                "etiqueta": "Travesía / zona periurbana",
                "asimilacion_8_1_ic": "Zona periurbana / travesía (Tabla 1 apdo. 2.6; fig. 165)",
                "dimensiones_mm": {
                    "triangular": "900 (lado)",
                    "circular": "600 (diámetro)",
                    "octogonal": "600 (diámetro inscrito)",
                    "cuadrada": "600 × 600",
                    "rectangular": "600 × 900",
                },
                "dimensiones_texto_34": {
                    "P": "Señales tipo «P»: 900 mm de lado.",
                    "R": "Señales tipo «R»: 600 mm de diámetro (R-2 STOP: 600 mm de diámetro inscrito).",
                    "S": "Señales tipo «S»: 600 × 600 mm (rectangulares: 600 × 900 mm).",
                },
                "altura_libre_m": "2,20 m mínimo en zona con itinerario peatonal (Orden TMA/851/2021, de 23 de julio); 1,50–1,80 m en ausencia de acera",
                "distancia_lateral_m": "0,50 m mínimo al bordillo en acera; en zona sin acera, 1,50 m (mín. 1,00 m justificado)",
                "retrorreflexion": {
                    "senales_fijas": "RA2",
                    "carteles": "RA3",
                    "paneles_complementarios": "RA2 (misma clase que la señal acompañada)",
                    "nota_ra3": "Se recomienda clase RA3-ZB en travesías, glorietas e intersecciones complejas.",
                },
            },
            "convencional": {
                "etiqueta": "Carretera convencional (con arcén)",
                "asimilacion_8_1_ic": "Carretera convencional con arcén (fig. 165 y fig. 191)",
                "dimensiones_mm": {
                    "triangular": "1350 (lado)",
                    "circular": "900 (diámetro)",
                    "octogonal": "900 (diámetro inscrito)",
                    "cuadrada": "900 × 900",
                    "rectangular": "900 × 1350",
                },
                "dimensiones_texto_34": {
                    "P": "Señales tipo «P»: 1.350 mm de lado.",
                    "R": "Señales tipo «R»: 900 mm de diámetro (R-2 STOP: 900 mm de diámetro inscrito).",
                    "S": "Señales tipo «S»: 900 × 900 mm (rectangulares: 900 × 1.350 mm).",
                },
                "altura_libre_m": "1,80 m (arcén ≥ 1,5 m) o 1,50 m (arcén < 1,5 m); carteles flecha ≥ 2,20 m (fig. 191)",
                "distancia_lateral_m": "2,50 m mínimo al borde de calzada (arcén ≥ 1,5 m) o 1,50 m (mín. 1,00 m justificado); ≥ 0,50 m del borde exterior del arcén",
                "retrorreflexion": {
                    "senales_fijas": "RA2",
                    "carteles": "RA2",
                    "paneles_complementarios": "RA2 (misma clase que la señal acompañada)",
                    "nota_ra3": "Se recomienda RA3-ZB en entornos complejos, glorietas, intersecciones o baja iluminación.",
                },
            },
            "autovia": {
                "etiqueta": "Autopista y autovía",
                "asimilacion_8_1_ic": "Autopistas y autovías (fig. 81, fig. 109–112 y RD 465/2025 Tomo II)",
                "dimensiones_mm": {
                    "triangular": "1750 (lado)",
                    "circular": "1200 (diámetro)",
                    "octogonal": "1200 (diámetro inscrito)",
                    "cuadrada": "1200 × 1200",
                    "rectangular": "1200 × 1800",
                },
                "dimensiones_texto_34": {
                    "P": "Señales tipo «P»: 1.750 mm de lado.",
                    "R": "Señales tipo «R»: 1.200 mm de diámetro (R-2 STOP: 1.200 mm de diámetro inscrito).",
                    "S": "Señales tipo «S»: 1.200 × 1.200 mm (rectangulares: 1.200 × 1.800 mm).",
                },
                "altura_libre_m": "2,00 m en márgenes; carteles flecha ≥ 2,20 m; pórticos/banderolas ≥ 5,50 m",
                "distancia_lateral_m": "3,00 m mínimo al borde exterior de calzada y 0,70 m mínimo al borde exterior del arcén",
                "retrorreflexion": {
                    "senales_fijas": "RA2",
                    "carteles": "RA3",
                    "paneles_complementarios": "RA2 / RA3 (misma clase que la señal o cartel acompañado)",
                    "nota_ra3": "Se recomienda RA3-ZA para carteles y paneles complementarios en tramos interurbanos de autopistas y autovías.",
                },
            },
        },
        "clases_retrorreflexion": {
            "RA1": "Nivel básico (no mínimo para vías principales de nueva ejecución según Tabla 1 de 8.1-IC; aplicable en señalización auxiliar o interna).",
            "RA2": "Clase mínima general exigida para señales de contenido fijo en todas las vías (Tabla 1, apdo. 2.6 de 8.1-IC) y carteles en carreteras convencionales.",
            "RA3": "Clase mínima exigida para carteles en autopistas, autovías y zonas periurbanas/travesías. Subdivisiones: RA3-ZA (autopistas/autovías), RA3-ZB (entornos complejos/periurbano), RA3-ZC (zonas urbanas).",
        },
    }


def _clasificar_forma_vertical(codigo: str, subgrupo: str) -> str:
    """Determina la forma geométrica reglamentaria según serie y código oficial."""
    c = codigo.upper()
    if c == "R-2":
        return "octogonal"
    if c == "R-1":
        return "triangular"
    if c == "R-3":
        return "cuadrada"
    if c == "R-4":
        return "cuadrada"
    if c.startswith("P-"):
        return "triangular"
    if c.startswith("R-"):
        return "circular"
    if c.startswith("S-8"):
        return "rectangular"
    # Señales de indicación S-: según serie oficial RD 465/2025
    num_m = re.match(r"S-(\d+)", c)
    if num_m:
        num = int(num_m.group(1))
        if num in {1, 2, 3, 4, 5, 6, 7, 11, 13, 15, 16, 17, 18, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 37, 38, 39, 40, 41, 42, 43, 44, 45, 46, 47, 48, 49}:
            if c in {"S-11b", "S-12a", "S-12b", "S-15a", "S-15b", "S-15c", "S-15d"}:
                return "rectangular"
            return "cuadrada"
        if num >= 100:
            return "rectangular"
    return "rectangular"


def _grupo_desde_codigo(codigo: str) -> str:
    c = codigo.upper()
    if c.startswith("P-"):
        return "peligro"
    if c.startswith("R-"):
        return "reglamentacion"
    return "indicacion"


def _extraer_entradas_boe_pagina(texto: str) -> List[Dict[str, str]]:
    """Parsea las fichas (código, nombre, descripción) de una página de Tomo I del BOE."""
    lineas_raw = [ln.strip() for ln in texto.splitlines()]
    lineas: List[str] = []
    for ln in lineas_raw:
        if not ln:
            continue
        if any(
            skip in ln
            for skip in (
                "BOLETÍN OFICIAL DEL ESTADO",
                "Verificable en https://www.boe.es",
                "cve: BOE-A-2025-12199",
                "Núm. 145",
                "Sec. I.",
            )
        ):
            continue
        lineas.append(ln)

    pat_codigo = re.compile(r"^([PRS]-\d+[a-z]?)(?:\s+(.*))?$")
    entradas: List[Dict[str, str]] = []
    actual: Optional[Dict[str, Any]] = None
    en_descripcion = False

    for ln in lineas:
        # Ignorar cabeceras de sección en mayúsculas puras
        if ln.isupper() and len(ln) > 4 and not pat_codigo.match(ln):
            continue
        if re.match(r"^3\.\d+\s+", ln):
            continue

        m = pat_codigo.match(ln)
        if m:
            if actual:
                entradas.append({
                    "codigo": actual["codigo"],
                    "nombre": re.sub(r"\s+", " ", actual["nombre"]).strip(),
                    "descripcion": re.sub(r"\s+", " ", " ".join(actual["desc"])).strip(),
                })
            nombre_ini = (m.group(2) or "").strip()
            actual = {
                "codigo": m.group(1),
                "nombre": nombre_ini,
                "desc": [],
            }
            en_descripcion = False
            continue

        if actual is None:
            continue

        # Detectar si la línea continúa un título largo o inicia la descripción
        if not en_descripcion and not actual["desc"]:
            # Si ya hay nombre y la línea empieza por palabra típica de definición, pasamos a desc
            inicio_desc = re.match(
                r"^(Peligro|Indica|Prohibición|Prohíbe|Obligación|Obliga|Fin\b|Ceder|Advierte|Señaliza|Preseñaliza|Identifica|Confirma|Panel\b|Se\b|Esta\b|Informa|Recuerda|Anuncia|Limita|Autoriza|Establece|En\b|Desde\b|A\s+la|Permite|Muestra|Del\b|Corresponde|Significa|Expresa|Advierte)",
                ln,
            )
            if not actual["nombre"]:
                actual["nombre"] = ln
            elif inicio_desc or actual["nombre"].endswith("."):
                en_descripcion = True
                actual["desc"].append(ln)
            else:
                # Si la línea termina con punto y el título ya tiene varias palabras, suele ser descripción
                if len(actual["nombre"]) < 95 and not ln.endswith("."):
                    actual["nombre"] += " " + ln
                else:
                    en_descripcion = True
                    actual["desc"].append(ln)
        else:
            actual["desc"].append(ln)

    if actual:
        entradas.append({
            "codigo": actual["codigo"],
            "nombre": re.sub(r"\s+", " ", actual["nombre"]).strip(),
            "descripcion": re.sub(r"\s+", " ", " ".join(actual["desc"])).strip(),
        })
    return entradas


def _buscar_y_codigos_pdfium(pdfium_page: Any, codigos: List[str]) -> Dict[str, float]:
    """Localiza la coordenada Y (superior, en puntos PDF) de cada código en la página."""
    tp = pdfium_page.get_textpage()
    y_map: Dict[str, float] = {}
    ultimo_cursor = 0
    texto_full = tp.get_text_range()
    for cod in codigos:
        pos = texto_full.find(cod, ultimo_cursor)
        if pos == -1:
            pos = texto_full.find(cod)
        if pos != -1:
            # Verificar que es inicio de token (evita coincidir S-1 dentro de S-13)
            while pos != -1:
                antes = texto_full[pos - 1] if pos > 0 else "\n"
                despues = texto_full[pos + len(cod)] if pos + len(cod) < len(texto_full) else " "
                if antes in ("\n", "\r", " ", "\t") and despues in (" ", "\n", "\r", "\t", "\xa0"):
                    break
                pos = texto_full.find(cod, pos + 1)
            if pos != -1:
                try:
                    box = tp.get_charbox(pos)
                    y_map[cod] = float(box[3])
                    ultimo_cursor = pos + len(cod)
                except Exception:
                    pass
    return y_map


def construir_catalogo_vertical(
    pdf_boe: Path,
    pdf_81ic: Path,
    docx_respaldo: Path,
    verbose: bool = True,
) -> Dict[str, Any]:
    """Extrae el catálogo vertical oficial de `BOE-A-2025-12199.pdf` (Tomo I) y
    parámetros normativos de `norma81ic.pdf`."""
    DIR_IMG_VERTICALES.mkdir(parents=True, exist_ok=True)
    _, vert_fb = _extraer_respaldos_docx(docx_respaldo)

    reader = PdfReader(str(pdf_boe))
    pdf_doc = pdfium.PdfDocument(str(pdf_boe))

    # Mapeo de secciones Tomo I (verificado en BOE-A-2025-12199.pdf, págs. 34–149)
    seccion_actual = "Señales de advertencia de peligro"
    pat_sec = re.compile(r"^3\.(\d+)\s+(.+)$", re.M)

    senales: Dict[str, Any] = {}
    img_ok = 0
    img_fb = 0
    img_missing: List[str] = []

    for pno in range(34, 150):
        p_idx = pno - 1
        page_obj = reader.pages[p_idx]
        texto = (page_obj.extract_text() or "").replace("\xa0", " ")

        m_sec = pat_sec.search(texto)
        if m_sec:
            sec_tit = re.sub(r"\s+", " ", m_sec.group(2)).strip()
            if len(sec_tit) < 80:
                seccion_actual = sec_tit.capitalize()
            # Las páginas de portada de sección (ej. p34, p44) no contienen fichas
            if not re.search(r"^[PRS]-\d+[a-z]?\s", texto, re.M):
                continue

        entradas = _extraer_entradas_boe_pagina(texto)
        if not entradas:
            continue

        # Obtener imágenes en coordenadas de página (solo de la columna izquierda de pictogramas)
        pw = float(page_obj.mediabox.width)
        ph = float(page_obj.mediabox.height)
        raw_imgs = _extraer_bboxes_imagenes(page_obj, reader)
        # Filtrar logos de cabecera/pie BOE (arriba de y=755 o fuera del cuerpo)
        cand_imgs = [
            im for im in raw_imgs
            if 60.0 < im["yc"] < 755.0 and im["w"] >= 16.0 and im["h"] >= 12.0
        ]
        cand_imgs.sort(key=lambda b: -b["yc"])

        p_pdfium = pdf_doc[p_idx]
        codigos_pag = [e["codigo"] for e in entradas]
        y_codigos = _buscar_y_codigos_pdfium(p_pdfium, codigos_pag)

        # Renderizar página una sola vez a escala 2.5 (≈180 DPI, nítido y ligero)
        pil_page: Optional[Image.Image] = None
        if cand_imgs:
            pil_page = p_pdfium.render(scale=2.5).to_pil().convert("RGB")

        # Emparejamiento estricto por proximidad vertical (Y) sin repetir imagen
        usadas = set()
        asignacion: Dict[str, Dict[str, Any]] = {}

        if len(cand_imgs) == len(entradas):
            # Si coinciden en número, comprobar que el orden vertical es coherente
            orden_ok = True
            for ent, im_info in zip(entradas, cand_imgs):
                yc_txt = y_codigos.get(ent["codigo"])
                if yc_txt is not None and abs(yc_txt - im_info["yc"]) > 110.0:
                    orden_ok = False
                    break
            if orden_ok:
                for ent, im_info in zip(entradas, cand_imgs):
                    asignacion[ent["codigo"]] = im_info

        if not asignacion and cand_imgs:
            for ent in entradas:
                cod = ent["codigo"]
                yc_txt = y_codigos.get(cod)
                if yc_txt is None:
                    continue
                mejor_i = None
                mejor_d = 1e9
                for i, im_info in enumerate(cand_imgs):
                    if i in usadas:
                        continue
                    # En BOE la imagen está ligeramente por debajo o centrada respecto al título
                    d = abs((yc_txt - 18.0) - im_info["yc"])
                    if d < mejor_d:
                        mejor_d = d
                        mejor_i = i
                if mejor_i is not None and mejor_d < 85.0:
                    usadas.add(mejor_i)
                    asignacion[cod] = cand_imgs[mejor_i]

        for ent in entradas:
            cod = ent["codigo"]
            # Evitar sobreescribir una ficha buena ya registrada si aparece un duplicado incidental
            if cod in senales:
                continue

            destino = DIR_IMG_VERTICALES / f"{cod}.png"
            imagen_rel: Optional[str] = f"catalogo_senalizacion/imagenes/verticales/{cod}.png"
            origen_img: Optional[str] = None

            im_info = asignacion.get(cod)
            if im_info is not None and pil_page is not None:
                crop = _recortar_bbox_render(pil_page, pw, ph, im_info["bbox"], margen_pt=2.5)
                if _imagen_no_vacia(crop):
                    _recortar_blanco(crop, padding_px=6).save(destino, "PNG", optimize=True)
                    origen_img = f"BOE-A-2025-12199.pdf (pág. {pno})"
                    img_ok += 1

            if origen_img is None and cod in vert_fb:
                _guardar_bytes_png(vert_fb[cod], destino)
                origen_img = "respaldo_docx"
                img_fb += 1

            if origen_img is None:
                imagen_rel = None
                img_missing.append(cod)

            grupo = _grupo_desde_codigo(cod)
            senales[cod] = {
                "codigo": cod,
                "grupo": grupo,
                "subgrupo": seccion_actual,
                "nombre": ent["nombre"],
                "descripcion_normativa": ent["descripcion"] or ent["nombre"],
                "forma": _clasificar_forma_vertical(cod, seccion_actual),
                "imagen": imagen_rel,
                "imagen_origen": origen_img,
                "pagina_boe": pno,
            }

    # Añadir entrada oficial específica para plazas reservadas PMR según RD 465/2025
    # (Anexo I, Tomo I, apdo. 2.8, pág. PDF 32; pictograma oficial en pág. PDF 152)
    pil_p152 = pdf_doc[151].render(scale=3.0).to_pil().convert("RGB")
    pw_152, ph_152 = pdf_doc[151].get_size()
    # Recortar estrictamente dentro del marco de la celda (col 2, fila 4), sin líneas de tabla ni texto inferior
    crop_pmr = _recortar_bbox_render(pil_p152, pw_152, ph_152, (206, 400.5, 252, 444), margen_pt=0.0)
    destino_pmr = DIR_IMG_VERTICALES / "S-17-PMR.png"
    pmr_icon = _recortar_blanco(crop_pmr, padding_px=4).convert("L")
    ruta_s17 = DIR_IMG_VERTICALES / "S-17.png"
    if ruta_s17.exists():
        # Componer señal oficial S-17 (P azul) + pictograma PMR blanco del BOE pág. 152 (apdo. 2.8 RD 465/2025)
        import numpy as np
        from PIL import ImageDraw

        s17_img = Image.open(ruta_s17).convert("RGBA")
        w_c, h_c = s17_img.width * 2, s17_img.height * 2
        base_c = s17_img.resize((w_c, h_c), Image.Resampling.LANCZOS)
        pmr_arr = np.array(pmr_icon)
        alpha_arr = np.clip((220 - pmr_arr.astype(np.int16)) * 2, 0, 255).astype(np.uint8)
        pmr_white = Image.new("RGBA", pmr_icon.size, (255, 255, 255, 0))
        pmr_white.putalpha(Image.fromarray(alpha_arr))
        blue_px = base_c.getpixel((int(w_c * 0.22), int(h_c * 0.50)))
        draw_c = ImageDraw.Draw(base_c)
        bw_c, bh_c = int(w_c * 0.30), int(h_c * 0.30)
        bx1_c, by1_c = int(w_c * 0.88), int(h_c * 0.88)
        bx0_c, by0_c = bx1_c - bw_c, by1_c - bh_c
        draw_c.rounded_rectangle([bx0_c - 3, by0_c - 3, bx1_c + 3, by1_c + 3], radius=8, fill=(255, 255, 255, 255))
        draw_c.rounded_rectangle([bx0_c, by0_c, bx1_c, by1_c], radius=6, fill=blue_px)
        icon_sz = int(min(bw_c, bh_c) * 0.82)
        pmr_small = pmr_white.resize((icon_sz, icon_sz), Image.Resampling.LANCZOS)
        base_c.alpha_composite(pmr_small, (bx0_c + (bw_c - icon_sz) // 2, by0_c + (bh_c - icon_sz) // 2))
        out_pmr = Image.new("RGB", base_c.size, (255, 255, 255))
        out_pmr.paste(base_c, mask=base_c.split()[-1])
        out_pmr.save(destino_pmr, "PNG", optimize=True)
    else:
        _recortar_blanco(crop_pmr, padding_px=8).save(destino_pmr, "PNG", optimize=True)
    senales["S-17-PMR"] = {
        "codigo": "S-17-PMR",
        "grupo": "indicacion",
        "subgrupo": "Señales de indicaciones generales (apdo. 2.8 PMR)",
        "nombre": "Estacionamiento reservado para personas con movilidad reducida (PMR)",
        "descripcion_normativa": (
            "Según el apartado 2.8 del Anexo I (Tomo I) del RD 465/2025 (BOE-A-2025-12199), "
            "las plazas de aparcamiento reservadas para personas con movilidad reducida podrán señalizarse "
            "con una señal en la que figure únicamente el Símbolo de accesibilidad para la movilidad "
            "(Norma UNE 41501), o bien con una señal S-17 (Estacionamiento) que incluya dicho símbolo "
            "(pudiendo acompañarse de un panel complementario S-860 si se precisa aclaración o delimitación)."
        ),
        "forma": "cuadrada",
        "imagen": "catalogo_senalizacion/imagenes/verticales/S-17-PMR.png",
        "imagen_origen": "BOE-A-2025-12199.pdf (pág. 152, pictograma PMR)",
        "pagina_boe": 32,
        "referencia_une": "Norma UNE 41501",
        "panel_complementario_sugerido": "S-860",
    }
    if "S-17a" in vert_fb:
        destino_une = DIR_IMG_VERTICALES / "S-PMR-UNE41501.png"
        _guardar_bytes_png(vert_fb["S-17a"], destino_une)
        senales["S-PMR-UNE41501"] = {
            "codigo": "S-PMR-UNE41501",
            "grupo": "indicacion",
            "subgrupo": "Señales de indicaciones generales (apdo. 2.8 PMR)",
            "nombre": "Símbolo de accesibilidad para la movilidad (Norma UNE 41501)",
            "descripcion_normativa": (
                "Señal cuadrada azul con únicamente el Símbolo de accesibilidad para la movilidad "
                "(Norma UNE 41501), admitida por el apartado 2.8 del Anexo I (Tomo I) del RD 465/2025 "
                "para señalizar plazas reservadas a personas con movilidad reducida (PMR). "
                "En planos anteriores solía codificarse erróneamente como S-17a."
            ),
            "forma": "cuadrada",
            "imagen": "catalogo_senalizacion/imagenes/verticales/S-PMR-UNE41501.png",
            "imagen_origen": "respaldo_docx (plantilla base Anejo 8, antiguo uso S-17a)",
            "pagina_boe": 32,
            "referencia_une": "Norma UNE 41501",
        }

    # Garantizar respaldo de señales de la plantilla base si faltase alguna
    for cod, raw_bytes in vert_fb.items():
        if cod not in senales:
            continue
        if not senales[cod]["imagen"]:
            destino = DIR_IMG_VERTICALES / f"{cod}.png"
            _guardar_bytes_png(raw_bytes, destino)
            senales[cod]["imagen"] = f"catalogo_senalizacion/imagenes/verticales/{cod}.png"
            senales[cod]["imagen_origen"] = "respaldo_docx"
            img_fb += 1
            if cod in img_missing:
                img_missing.remove(cod)

    # Extraer verificación breve de texto desde norma81ic.pdf (Tabla 1 de retrorreflectancia)
    r81 = PdfReader(str(pdf_81ic))
    txt_retro = (r81.pages[24].extract_text() or "") if len(r81.pages) >= 25 else ""
    tiene_tabla_retro = "RA2" in txt_retro and "RA3" in txt_retro

    salida = {
        "metadatos": {
            "titulo": "Catálogo Oficial de Señalización Vertical — RD 465/2025 y Norma 8.1-IC",
            "fuentes": [pdf_boe.name, pdf_81ic.name],
            "normativa": "Real Decreto 465/2025, de 10 de junio (BOE-A-2025-12199) / Norma 8.1-IC",
            "verificacion_tabla_retro_8_1_ic": tiene_tabla_retro,
            "total_codigos": len(senales),
            "imagenes_boe": img_ok + 1,
            "imagenes_respaldo_docx": img_fb + (1 if "S-17a" in vert_fb else 0),
            "imagenes_faltantes": len(img_missing),
        },
        "parametros_normativos": _parametros_normativos_8_1_ic(),
        "equivalencias_renombradas_rd465": {
            # Códigos clásicos cuya denominación o variante ha sido revisada/actualizada por RD 465/2025
            "R-100": "Actualización de pictograma y redacción en RD 465/2025.",
            "R-101": "Vigente en RD 465/2025 (Entrada prohibida).",
            "R-2": "Vigente en RD 465/2025 (Detención obligatoria - STOP, rediseño tipográfico).",
            "R-308c": "Verificar código actualizado de estacionamiento prohibido según Anexo I del RD 465/2025.",
            "R-308d": "Verificar código actualizado de estacionamiento prohibido según Anexo I del RD 465/2025.",
            "P-20": "Sustituida/desdoblada en RD 465/2025 por P-20a (peatones) y variantes específicas (p. ej., P-20b/P-20c).",
            "P-21": "Revisar variante actualizada (P-21a/P-21b) en RD 465/2025 (proximidad de lugar frecuentado por niños/mayores).",
            "S-13": "Vigente en RD 465/2025 (Situación de un paso para peatones, pictograma actualizado).",
            "S-17": "Vigente en RD 465/2025 (Estacionamiento). Para plazas reservadas PMR, incluir el Símbolo de accesibilidad (Norma UNE 41501) según apdo. 2.8 del Anexo I.",
            "S-17a": (
                "ATENCIÓN CAMBIO RD 465/2025: En el BOE-A-2025-12199, el código S-17a designa "
                "«Estacionamiento de necesidad» (acceso a farmacia, hospital, etc. con limitación temporal), "
                "y NO estacionamiento reservado para PMR como en planos anteriores. Si la plaza es para PMR, "
                "sustituir por señal S-17 con Símbolo de accesibilidad para la movilidad o señal aislada con "
                "dicho símbolo (Norma UNE 41501; RD 465/2025 Anexo I apdo. 2.8; panel S-860 opcional). "
                "Consultar entradas S-17-PMR y S-PMR-UNE41501 del catálogo."
            ),
        },
        "senales": senales,
    }
    JSON_VERTICAL.write_text(json.dumps(salida, ensure_ascii=False, indent=2), encoding="utf-8")
    if verbose:
        print(
            f"[Vertical RD 465/2025 + 8.1-IC] {len(senales)} señales guardadas en {JSON_VERTICAL.name} "
            f"(PNG BOE: {img_ok}, respaldo DOCX: {img_fb}, sin imagen: {len(img_missing)})"
        )
    return salida


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Construye los catálogos offline (JSON + PNG) de señalización vial."
    )
    parser.add_argument("--pdf-marcas", type=Path, default=PDF_MARCAS_DEF)
    parser.add_argument("--pdf-81ic", type=Path, default=PDF_81IC_DEF)
    parser.add_argument("--pdf-boe", type=Path, default=PDF_BOE_DEF)
    parser.add_argument("--docx-respaldo", type=Path, default=DOCX_RESPALDO_DEF)
    args = parser.parse_args()

    # Garantizar estructura de carpetas del módulo
    for d in (
        DIR_CATALOGO,
        DIR_IMG_MARCAS,
        DIR_IMG_VERTICALES,
        BASE_DIR / "entrada" / "senalizacion",
        BASE_DIR / "salidas" / "Anejo Senalizacion",
    ):
        d.mkdir(parents=True, exist_ok=True)

    for ruta in (args.pdf_marcas, args.pdf_81ic, args.pdf_boe):
        if not ruta.exists():
            print(f"ERROR: No se encontró el archivo normativo: {ruta}", file=sys.stderr)
            return 1

    print("Construyendo catálogos normativos de señalización vial...")
    construir_catalogo_marcas(args.pdf_marcas, args.docx_respaldo)
    construir_catalogo_vertical(args.pdf_boe, args.pdf_81ic, args.docx_respaldo)
    print("Catálogos construidos correctamente.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
