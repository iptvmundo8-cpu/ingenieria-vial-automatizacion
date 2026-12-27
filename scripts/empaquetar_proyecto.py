#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Motor de Empaquetado Final de Memorias y Anejos de Ingeniería Civil.

Implementa 6 fases configurables mediante JSON (`orden_proyecto.json`) o desde
la interfaz web (`scripts/app_empaquetador.py`):
  A) Control de calidad previo (QA) en .docx y .pdf
  B) Revisión y unificación de formato en Word (sobre copias temporales)
  C) Actualización de índices y exportación fiel a PDF vía Word COM (pywin32)
  D) Portadillas separadoras e Índice General automático (reportlab)
  E) Unión, marcadores clicables, foliado inteligente, marca de agua y compresión
  F) Informe de entrega en Excel (.xlsx) y texto (.txt)
"""

from __future__ import annotations

import argparse
import copy
import datetime
import io
import json
import math
import os
import re
import shutil
import tempfile
import unicodedata
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Sequence, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from PIL import Image as PILImage
from pypdf import PdfReader, PdfWriter, Transformation
from pypdf.generic import NameObject
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.pdfgen import canvas as rl_canvas

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor


# ---------------------------------------------------------------------------
# Constantes y utilidades
# ---------------------------------------------------------------------------

WORD_ERROR_PATTERNS = [
    "¡Error! Marcador no definido",
    "¡Error! Referencia",
    "Error! Reference source not found",
    "¡Error! No se encuentra el origen de la referencia",
    "¡Error!",
    "Error! Bookmark not defined",
]

PENDING_REGEXES = [
    re.compile(r"\[NOMBRE\s+DEL\s+PROYECTO\]", re.IGNORECASE),
    re.compile(r"\[PENDIENTE\]", re.IGNORECASE),
    re.compile(r"\bTODO\b"),
    re.compile(r"\bXXX\b"),
]

ALLOWED_NON_STANDARD_FONT_STYLES = {
    "heading 1",
    "heading 2",
    "heading 3",
    "heading 4",
    "título 1",
    "título 2",
    "título 3",
    "título 4",
    "titulo 1",
    "titulo 2",
    "titulo 3",
    "titulo 4",
    "título portada",
    "titulo portada",
    "title",
    "subtitle",
    "título",
    "subtítulo",
}

SYMBOL_FONTS = {"symbol", "wingdings", "wingdings 2", "wingdings 3", "webdings", "cambria math"}


def normalizar_texto(texto: str) -> str:
    """Elimina tildes, pasa a minúsculas y colapsa espacios."""
    if not texto:
        return ""
    nfkd = unicodedata.normalize("NFKD", texto)
    sin_tildes = "".join(c for c in nfkd if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", sin_tildes).strip().lower()


def limpiar_nombre_marcador(nombre_archivo: str) -> str:
    """Limpia un nombre de archivo para usarlo como título de marcador."""
    stem = Path(nombre_archivo).stem
    # Quitar sufijos habituales: _RB, _v1, _v2, fechas _151026 / _20261227
    limpio = re.sub(r"(?:_|-)(?:RB|rb|v\d+|V\d+|\d{6,8})(?=$|_|-)", "", stem)
    limpio = re.sub(r"(?:_|-)(?:RB|rb|v\d+|V\d+|\d{6,8})(?=$|_|-)", "", limpio)
    # Quitar prefijo numérico tipo 01_ o 01- si va seguido de texto
    limpio = re.sub(r"^\d{1,2}[_\-\s]+(?=[A-Za-zÁÉÍÓÚáéíóúÑñ])", "", limpio)
    limpio = limpio.replace("_", " ")
    limpio = re.sub(r"\s+", " ", limpio).strip(" -_")
    return limpio or stem


def es_excluido_por_defecto(nombre_archivo: str) -> bool:
    """Devuelve True si el nombre sugiere Plano, Portada o Carátula."""
    norm = normalizar_texto(nombre_archivo)
    return any(k in norm for k in ("plano", "portada", "caratula"))


def es_portada(nombre_archivo: str, titulo: str = "", tipo: str = "") -> bool:
    """Determina si un bloque corresponde a la Portada General."""
    if tipo.upper() == "PORTADA":
        return True
    norm = normalizar_texto(f"{nombre_archivo} {titulo}")
    return "portada" in norm or "caratula" in norm


def inferir_etiqueta_portadilla(doc_cfg: Dict[str, Any]) -> str:
    """Infiere etiqueta superior de portadilla (ej. DOCUMENTO Nº 1 / ANEJO Nº 3)."""
    etiqueta = (doc_cfg.get("etiqueta_portadilla") or "").strip()
    if etiqueta:
        return etiqueta.upper()
    titulo = doc_cfg.get("titulo_marcador") or doc_cfg.get("archivo") or ""
    m_doc = re.search(r"(documento\s*n[º°o.]*\s*\d+)", titulo, re.IGNORECASE)
    if m_doc:
        return m_doc.group(1).upper()
    m_anejo = re.search(r"(anejo\s*(?:n[º°o.]*)?\s*\d+)", titulo, re.IGNORECASE)
    if m_anejo:
        return m_anejo.group(1).upper()
    tipo = (doc_cfg.get("tipo") or "").strip().upper()
    if tipo in ("DOCUMENTO", "ANEJO", "PLANOS"):
        return tipo
    return "DOCUMENTO"


def slug_seguro(texto: str) -> str:
    """Genera un nombre seguro para archivos a partir de un título."""
    norm = unicodedata.normalize("NFKD", texto or "Proyecto")
    ascii_txt = norm.encode("ascii", "ignore").decode("ascii")
    slug = re.sub(r"[^A-Za-z0-9\-_]+", "_", ascii_txt).strip("_")
    return slug[:60] or "Proyecto"


# ---------------------------------------------------------------------------
# Estructuras de datos
# ---------------------------------------------------------------------------

@dataclass
class QAIssue:
    documento: str
    severidad: str  # ERROR | AVISO | INFO
    tipo: str
    detalle: str


@dataclass
class BloqueResumen:
    orden: int
    archivo: str
    titulo_marcador: str
    portadilla: bool
    foliado: bool
    formatos_pagina: str
    pag_inicial: int
    pag_final: int
    num_paginas: int
    peso_individual_mb: float
    pdf_path: str = ""
    es_portada_general: bool = False


# ---------------------------------------------------------------------------
# Fase A: Control de Calidad Previo (QA)
# ---------------------------------------------------------------------------

def _iter_paragraphs_docx(doc: Document):
    """Itera tuplas (ubicacion, paragraph) en cuerpo, tablas, cabeceras y pies."""
    for p in doc.paragraphs:
        yield ("Cuerpo", p)
    for t_idx, table in enumerate(doc.tables, start=1):
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    yield (f"Tabla {t_idx}", p)
    for s_idx, section in enumerate(doc.sections, start=1):
        for label, hf in (
            (f"Encabezado S{s_idx}", section.header),
            (f"Encabezado 1ª pág S{s_idx}", section.first_page_header),
            (f"Encabezado par S{s_idx}", section.even_page_header),
            (f"Pie S{s_idx}", section.footer),
            (f"Pie 1ª pág S{s_idx}", section.first_page_footer),
            (f"Pie par S{s_idx}", section.even_page_footer),
        ):
            if hf is not None:
                for p in hf.paragraphs:
                    yield (label, p)
                for table in hf.tables:
                    for row in table.rows:
                        for cell in row.cells:
                            for p in cell.paragraphs:
                                yield (f"{label} (tabla)", p)


def _check_broken_images_docx(doc: Document, doc_name: str) -> List[QAIssue]:
    issues: List[QAIssue] = []
    part = doc.part
    rels = part.rels
    blips = doc.element.xpath(".//*[local-name()='blip']")
    checked_rids = set()
    for blip in blips:
        r_embed = blip.get(qn("r:embed")) or blip.get(qn("r:link"))
        if not r_embed or r_embed in checked_rids:
            continue
        checked_rids.add(r_embed)
        if r_embed not in rels:
            issues.append(
                QAIssue(doc_name, "ERROR", "Imagen rota", f"Relación de imagen '{r_embed}' inexistente.")
            )
            continue
        rel = rels[r_embed]
        if rel.is_external:
            issues.append(
                QAIssue(
                    doc_name,
                    "AVISO",
                    "Imagen vinculada externamente",
                    f"La imagen '{rel.target_ref}' está vinculada externamente y podría no mostrarse.",
                )
            )
        else:
            try:
                blob = rel.target_part.blob
                if not blob:
                    issues.append(
                        QAIssue(doc_name, "ERROR", "Imagen vacía", f"Imagen '{r_embed}' sin datos.")
                    )
            except Exception as exc:
                issues.append(
                    QAIssue(doc_name, "ERROR", "Imagen ilegible", f"Error leyendo '{r_embed}': {exc}")
                )
    return issues


def qa_docx(path: Path, titulo_proyecto: str, fuente_estandar: str) -> List[QAIssue]:
    """Ejecuta controles QA sobre un archivo .docx."""
    doc_name = path.name
    issues: List[QAIssue] = []
    try:
        doc = Document(str(path))
    except Exception as exc:
        return [QAIssue(doc_name, "ERROR", "Archivo ilegible", f"No se pudo abrir el DOCX: {exc}")]

    norm_titulo = normalizar_texto(titulo_proyecto)
    fuente_std_norm = normalizar_texto(fuente_estandar)
    non_std_fonts: Dict[str, int] = {}
    red_hits = 0
    header_checked_texts = set()

    for loc, p in _iter_paragraphs_docx(doc):
        txt = (p.text or "").strip()
        style_name = p.style.name if p.style else ""
        style_norm = normalizar_texto(style_name)

        # 1. Errores de Word
        for pat in WORD_ERROR_PATTERNS:
            if pat.lower() in txt.lower():
                issues.append(
                    QAIssue(doc_name, "ERROR", "Error de campo Word", f"[{loc}] Detectado '{pat}' en: {txt[:120]}")
                )
                break

        # 2. Marcadores pendientes
        for rx in PENDING_REGEXES:
            if rx.search(txt):
                issues.append(
                    QAIssue(doc_name, "AVISO", "Marcador pendiente", f"[{loc}] Texto pendiente ({rx.pattern}): {txt[:120]}")
                )

        # 3. Títulos vacíos
        if (
            style_norm.startswith("heading ")
            or style_norm.startswith("título ")
            or style_norm.startswith("titulo ")
        ) and not txt:
            # Ignorar si el párrafo contiene saltos o imágenes
            has_drawing = bool(p._element.xpath(".//*[local-name()='drawing']"))
            if not has_drawing:
                issues.append(
                    QAIssue(doc_name, "AVISO", "Título vacío", f"[{loc}] Párrafo con estilo '{style_name}' sin texto.")
                )

        # 4. Encabezado con título de otro proyecto
        if loc.startswith("Encabezado") and txt and norm_titulo:
            norm_h = normalizar_texto(txt)
            if norm_h not in header_checked_texts:
                header_checked_texts.add(norm_h)
                if len(norm_h) >= 18 and ("proyecto" in norm_h or "obra" in norm_h or "anejo" in norm_h):
                    if norm_titulo not in norm_h and norm_h not in norm_titulo:
                        # Comprobar coincidencia parcial de palabras clave significativas
                        palabras_proj = {w for w in norm_titulo.split() if len(w) > 4}
                        palabras_hdr = {w for w in norm_h.split() if len(w) > 4}
                        if palabras_proj and len(palabras_proj & palabras_hdr) / max(len(palabras_proj), 1) < 0.45:
                            issues.append(
                                QAIssue(
                                    doc_name,
                                    "AVISO",
                                    "Posible cabecera de otro proyecto",
                                    f"[{loc}] '{txt[:120]}' no coincide con '{titulo_proyecto[:80]}'.",
                                )
                            )

        # 5. Texto en rojo y fuentes fuera de estándar
        for run in p.runs:
            r_txt = (run.text or "").strip()
            if not r_txt:
                continue
            color = run.font.color
            if color is not None and color.rgb == RGBColor(0xFF, 0x00, 0x00):
                red_hits += 1
                if red_hits <= 5:
                    issues.append(
                        QAIssue(doc_name, "AVISO", "Texto en color rojo (#FF0000)", f"[{loc}] '{r_txt[:100]}'")
                    )
            font_name = run.font.name
            if font_name:
                fn_norm = normalizar_texto(font_name)
                if (
                    fn_norm != fuente_std_norm
                    and fn_norm not in SYMBOL_FONTS
                    and style_norm not in ALLOWED_NON_STANDARD_FONT_STYLES
                ):
                    non_std_fonts[font_name] = non_std_fonts.get(font_name, 0) + 1

    if red_hits > 5:
        issues.append(
            QAIssue(doc_name, "INFO", "Resumen texto rojo", f"Se omitieron {red_hits - 5} ocurrencias adicionales en rojo.")
        )

    if non_std_fonts:
        resumen_f = ", ".join(f"{k} ({v} runs)" for k, v in sorted(non_std_fonts.items()))
        issues.append(
            QAIssue(
                doc_name,
                "AVISO",
                "Fuentes distintas a estándar",
                f"Fuentes detectadas fuera de '{fuente_estandar}': {resumen_f}",
            )
        )

    issues.extend(_check_broken_images_docx(doc, doc_name))

    if not issues:
        issues.append(QAIssue(doc_name, "INFO", "QA correcto", "Sin incidencias detectadas."))
    return issues


def qa_pdf(path: Path) -> List[QAIssue]:
    """Ejecuta controles QA sobre un archivo .pdf externo."""
    doc_name = path.name
    issues: List[QAIssue] = []
    try:
        reader = PdfReader(str(path))
    except Exception as exc:
        return [QAIssue(doc_name, "ERROR", "PDF ilegible", f"No se pudo abrir el PDF: {exc}")]

    if reader.is_encrypted:
        issues.append(
            QAIssue(
                doc_name,
                "ERROR",
                "PDF cifrado/protegido",
                "El PDF está protegido o cifrado; puede fallar al unir o foliar.",
            )
        )
        try:
            reader.decrypt("")
        except Exception:
            return issues

    # Detectar firma digital en AcroForm o anotaciones
    has_sig = False
    try:
        root = reader.trailer.get("/Root", {})
        if hasattr(root, "get_object"):
            root = root.get_object()
        acro = root.get("/AcroForm")
        if acro:
            if hasattr(acro, "get_object"):
                acro = acro.get_object()
            sig_flags = acro.get("/SigFlags", 0)
            if sig_flags:
                has_sig = True
            fields = acro.get("/Fields", [])
            for f in fields:
                f_obj = f.get_object() if hasattr(f, "get_object") else f
                if f_obj.get("/FT") == "/Sig":
                    has_sig = True
                    break
        if not has_sig:
            for page in reader.pages:
                annots = page.get("/Annots", [])
                for a in annots:
                    a_obj = a.get_object() if hasattr(a, "get_object") else a
                    if a_obj.get("/FT") == "/Sig" or a_obj.get("/Subtype") == "/Widget" and a_obj.get("/V"):
                        v_obj = a_obj.get("/V")
                        if hasattr(v_obj, "get_object"):
                            v_obj = v_obj.get_object()
                        if isinstance(v_obj, dict) and v_obj.get("/Type") == "/Sig":
                            has_sig = True
                            break
                if has_sig:
                    break
    except Exception:
        pass

    if has_sig:
        issues.append(
            QAIssue(
                doc_name,
                "AVISO",
                "PDF con firma digital",
                "Contiene firma digital; modificarlo o foliarlo invalidará la firma original.",
            )
        )

    if not issues:
        issues.append(
            QAIssue(doc_name, "INFO", "QA correcto", f"PDF válido ({len(reader.pages)} páginas), sin cifrado ni firma.")
        )
    return issues


def ejecutar_qa(config: Dict[str, Any], progress_cb: Optional[Callable[[int, str], None]] = None) -> List[QAIssue]:
    """Ejecuta la Fase A (QA) sobre todos los documentos configurados."""
    proyecto = config.get("proyecto", {})
    opciones = config.get("opciones", {})
    carpeta_entrada = Path(opciones.get("carpeta_entrada") or "entrada/cierre_proyecto")
    titulo_proyecto = proyecto.get("titulo_proyecto", "")
    fuente_estandar = opciones.get("fuente_estandar", "Arial")

    docs_cfg = config.get("documentos", [])
    issues: List[QAIssue] = []
    total = max(len(docs_cfg), 1)
    for idx, dcfg in enumerate(docs_cfg, start=1):
        ruta = _resolver_ruta_doc(dcfg, carpeta_entrada)
        if progress_cb:
            progress_cb(int(idx / total * 100), f"QA ({idx}/{total}): {ruta.name}")
        if not ruta.exists():
            issues.append(QAIssue(ruta.name, "ERROR", "Archivo no encontrado", f"No existe: {ruta}"))
            continue
        ext = ruta.suffix.lower()
        if ext == ".docx":
            issues.extend(qa_docx(ruta, titulo_proyecto, fuente_estandar))
        elif ext == ".pdf":
            issues.extend(qa_pdf(ruta))
        else:
            issues.append(QAIssue(ruta.name, "AVISO", "Extensión no soportada", f"Extensión '{ext}' omitida."))
    return issues


# ---------------------------------------------------------------------------
# Fase B: Revisión y Unificación de Formato en Word
# ---------------------------------------------------------------------------

def _set_run_font_xml(run, font_name: str, size_pt: Optional[float] = None) -> None:
    """Fuerza fuente ASCII/hAnsi/CS en el XML del run."""
    run.font.name = font_name
    if size_pt is not None:
        run.font.size = Pt(size_pt)
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:cs"), font_name)


def _es_estilo_protegido(style_name: str) -> bool:
    s = normalizar_texto(style_name)
    return (
        s.startswith("heading ")
        or s.startswith("título ")
        or s.startswith("titulo ")
        or "portada" in s
        or s in ("title", "subtitle", "título", "subtítulo")
    )


def unificar_formato_docx(
    src_path: Path,
    dst_path: Path,
    fuente: str,
    tamano_pt: float,
    interlineado: float,
    unificar_cabecera_pie: bool,
    titulo_proyecto: str,
    titulo_anejo: str,
) -> None:
    """Crea una copia unificada del .docx sin tocar el archivo original."""
    shutil.copy2(src_path, dst_path)
    doc = Document(str(dst_path))

    # Ajustar estilo Normal base
    if "Normal" in doc.styles:
        normal_style = doc.styles["Normal"]
        normal_style.font.name = fuente
        normal_style.font.size = Pt(tamano_pt)
        normal_style.paragraph_format.line_spacing = interlineado

    # Cuerpo principal
    for p in doc.paragraphs:
        style_name = p.style.name if p.style else "Normal"
        if _es_estilo_protegido(style_name):
            # Solo unificar familia tipográfica en títulos sin tocar tamaño/negrita
            for run in p.runs:
                _set_run_font_xml(run, fuente, size_pt=None)
            continue
        p.paragraph_format.line_spacing = interlineado
        for run in p.runs:
            if run.font.name and normalizar_texto(run.font.name) in SYMBOL_FONTS:
                continue
            _set_run_font_xml(run, fuente, size_pt=tamano_pt)

    # Tablas (respetando bordes/colores y tamaños de encabezados si hubiera)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    style_name = p.style.name if p.style else "Normal"
                    if _es_estilo_protegido(style_name):
                        continue
                    for run in p.runs:
                        if run.font.name and normalizar_texto(run.font.name) in SYMBOL_FONTS:
                            continue
                        # En tablas mantener tamaño si es <= tamano_pt (ej. 9-10pt) o unificar si no tiene
                        target_sz = None if (run.font.size and run.font.size.pt <= tamano_pt) else tamano_pt
                        _set_run_font_xml(run, fuente, size_pt=target_sz)

    # Cabecera y pie si está activado
    if unificar_cabecera_pie:
        for section in doc.sections:
            header = section.header
            header.is_linked_to_previous = False
            _actualizar_parrafo_hf(header, titulo_proyecto.upper(), fuente, 8.5, align_right=False)

            footer = section.footer
            footer.is_linked_to_previous = False
            _actualizar_parrafo_hf(footer, titulo_anejo, fuente, 8.5, align_right=False)

    doc.save(str(dst_path))


def _actualizar_parrafo_hf(hf, texto: str, fuente: str, size_pt: float, align_right: bool = False) -> None:
    """Actualiza el texto de cabecera/pie manteniendo tablas o imágenes si existen."""
    if not hf.paragraphs:
        p = hf.add_paragraph(texto)
    else:
        p = hf.paragraphs[0]
        # Si tiene texto previo, reemplazarlo limpiamente
        p.text = texto
        for extra in hf.paragraphs[1:]:
            if extra.text.strip():
                extra.text = ""
    for run in p.runs:
        _set_run_font_xml(run, fuente, size_pt=size_pt)
        run.font.color.rgb = RGBColor(0x4A, 0x55, 0x68)


# ---------------------------------------------------------------------------
# Fase C: Actualización de Índices y Exportación a PDF (Word COM)
# ---------------------------------------------------------------------------

def exportar_docx_con_word_com(
    tareas_word: List[Tuple[Path, Path, str]],
    progress_cb: Optional[Callable[[int, str], None]] = None,
) -> List[QAIssue]:
    """Abre una única instancia invisible de Word COM, actualiza índices y exporta a PDF.

    tareas_word: lista de (docx_a_exportar, pdf_destino, nombre_original)
    """
    issues: List[QAIssue] = []
    if not tareas_word:
        return issues

    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    word = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0  # wdAlertsNone
        try:
            word.Options.UpdateFieldsAtPrint = True
        except Exception:
            pass

        total = len(tareas_word)
        for idx, (docx_path, pdf_path, orig_name) in enumerate(tareas_word, start=1):
            if progress_cb:
                progress_cb(int(idx / total * 100), f"Word COM ({idx}/{total}): {orig_name}")
            pdf_path.parent.mkdir(parents=True, exist_ok=True)
            doc = None
            try:
                doc = word.Documents.Open(
                    str(docx_path.resolve()),
                    ReadOnly=False,
                    AddToRecentFiles=False,
                    Visible=False,
                )
                # Actualizar campos en todo el documento y StoryRanges
                try:
                    doc.Fields.Update()
                except Exception:
                    pass
                try:
                    for story in doc.StoryRanges:
                        cur = story
                        while cur is not None:
                            try:
                                cur.Fields.Update()
                            except Exception:
                                pass
                            cur = cur.NextStoryRange
                except Exception:
                    pass

                # Actualizar Tablas de Contenido y Tablas de Figuras
                try:
                    for toc in doc.TablesOfContents:
                        toc.Update()
                except Exception:
                    pass
                try:
                    for tof in doc.TablesOfFigures:
                        tof.Update()
                except Exception:
                    pass

                # Comprobar si quedó algún ¡Error! tras actualizar
                try:
                    full_text = doc.Content.Text or ""
                    for pat in WORD_ERROR_PATTERNS:
                        if pat.lower() in full_text.lower():
                            issues.append(
                                QAIssue(
                                    orig_name,
                                    "ERROR",
                                    "Error tras actualizar índices",
                                    f"Persiste '{pat}' después de actualizar campos/TOC en Word.",
                                )
                            )
                            break
                except Exception:
                    pass

                # Exportar a PDF conservando marcadores de Título 1 / Título 2
                # ExportFormat=17 (wdExportFormatPDF), CreateBookmarks=1 (wdExportCreateHeadingBookmarks)
                doc.ExportAsFixedFormat(
                    OutputFileName=str(pdf_path.resolve()),
                    ExportFormat=17,
                    OpenAfterExport=False,
                    OptimizeFor=0,
                    Range=0,
                    From=1,
                    To=1,
                    Item=0,
                    IncludeDocProps=True,
                    KeepIRM=True,
                    CreateBookmarks=1,
                    DocStructureTags=True,
                    BitmapMissingFonts=True,
                    UseISO19005_1=False,
                )
            except Exception as exc:
                issues.append(
                    QAIssue(orig_name, "ERROR", "Fallo exportación Word COM", str(exc))
                )
            finally:
                if doc is not None:
                    try:
                        doc.Close(SaveChanges=0)
                    except Exception:
                        pass
    finally:
        if word is not None:
            try:
                word.Quit(SaveChanges=0)
            except Exception:
                pass
        pythoncom.CoUninitialize()

    return issues


# ---------------------------------------------------------------------------
# Fase D: Portadillas Separadoras e Índice General Automático (ReportLab)
# ---------------------------------------------------------------------------

def _wrap_text_rl(c: rl_canvas.Canvas, text: str, font_name: str, font_size: float, max_width: float) -> List[str]:
    words = text.split()
    lines: List[str] = []
    cur = ""
    for w in words:
        test = f"{cur} {w}".strip()
        if c.stringWidth(test, font_name, font_size) <= max_width:
            cur = test
        else:
            if cur:
                lines.append(cur)
            cur = w
    if cur:
        lines.append(cur)
    return lines or [""]


def generar_portadilla_pdf(
    dst_path: Path,
    etiqueta: str,
    titulo: str,
    proyecto: Dict[str, Any],
) -> None:
    """Genera una portadilla separadora A4 limpia en MAYÚSCULAS."""
    w, h = A4
    c = rl_canvas.Canvas(str(dst_path), pagesize=A4)

    azul_corp = colors.HexColor("#0F3A60")
    dorado_corp = colors.HexColor("#C9942A")
    gris_texto = colors.HexColor("#4A5568")
    gris_suave = colors.HexColor("#E2E8F0")

    # Banda lateral izquierda corporativa
    c.setFillColor(azul_corp)
    c.rect(0, 0, 12 * mm, h, stroke=0, fill=1)
    c.setFillColor(dorado_corp)
    c.rect(12 * mm, 0, 2.2 * mm, h, stroke=0, fill=1)

    # Logo estudio y escudo municipal opcionales en cabecera
    logo_path = Path(proyecto.get("logo_estudio") or "")
    if logo_path.is_file():
        try:
            c.drawImage(
                str(logo_path),
                26 * mm,
                h - 32 * mm,
                width=55 * mm,
                height=14 * mm,
                preserveAspectRatio=True,
                mask="auto",
            )
        except Exception:
            pass

    escudo_path = Path(proyecto.get("escudo_municipal") or "")
    if escudo_path.is_file():
        try:
            c.drawImage(
                str(escudo_path),
                w - 46 * mm,
                h - 34 * mm,
                width=22 * mm,
                height=22 * mm,
                preserveAspectRatio=True,
                mask="auto",
            )
        except Exception:
            pass

    # Etiqueta superior (DOCUMENTO Nº X / ANEJO Nº X)
    center_x = (w + 14 * mm) / 2.0
    c.setFillColor(dorado_corp)
    c.setFont("Helvetica-Bold", 13)
    c.drawCentredString(center_x, h * 0.60, (etiqueta or "DOCUMENTO").upper())

    # Línea de acento
    c.setStrokeColor(azul_corp)
    c.setLineWidth(1.8)
    c.line(center_x - 35 * mm, h * 0.575, center_x + 35 * mm, h * 0.575)

    # Título principal centrado en MAYÚSCULAS
    titulo_upper = (titulo or "").upper()
    c.setFillColor(azul_corp)
    font_size = 22
    lines = _wrap_text_rl(c, titulo_upper, "Helvetica-Bold", font_size, w - 58 * mm)
    if len(lines) > 3:
        font_size = 18
        lines = _wrap_text_rl(c, titulo_upper, "Helvetica-Bold", font_size, w - 58 * mm)
    c.setFont("Helvetica-Bold", font_size)
    y_start = h * 0.51 + (len(lines) - 1) * (font_size * 0.65)
    for i, line in enumerate(lines):
        c.drawCentredString(center_x, y_start - i * (font_size * 1.35), line)

    # Pie informativo del proyecto
    c.setStrokeColor(gris_suave)
    c.setLineWidth(0.8)
    c.line(26 * mm, 38 * mm, w - 20 * mm, 38 * mm)

    c.setFillColor(gris_texto)
    c.setFont("Helvetica-Bold", 8.5)
    proj_lines = _wrap_text_rl(c, (proyecto.get("titulo_proyecto") or "").upper(), "Helvetica-Bold", 8.5, w - 52 * mm)
    y_p = 32 * mm
    for pl in proj_lines[:2]:
        c.drawString(26 * mm, y_p, pl)
        y_p -= 4 * mm

    c.setFont("Helvetica", 8.5)
    meta = " | ".join(
        x
        for x in [
            proyecto.get("municipio", ""),
            f"Clave: {proyecto['clave']}" if proyecto.get("clave") else "",
            proyecto.get("fecha", ""),
        ]
        if x
    )
    if meta:
        c.drawString(26 * mm, 19 * mm, meta)

    c.showPage()
    c.save()


def generar_indice_general_pdf(
    dst_path: Path,
    filas: List[Dict[str, Any]],
    proyecto: Dict[str, Any],
) -> int:
    """Genera la(s) página(s) de ÍNDICE GENERAL DEL PROYECTO y devuelve cuántas páginas ocupa."""
    w, h = A4
    c = rl_canvas.Canvas(str(dst_path), pagesize=A4)

    azul_corp = colors.HexColor("#0F3A60")
    dorado_corp = colors.HexColor("#C9942A")
    gris_texto = colors.HexColor("#2D3748")
    gris_fila = colors.HexColor("#F7FAFC")
    gris_borde = colors.HexColor("#CBD5E0")

    def draw_header(page_num: int):
        c.setFillColor(azul_corp)
        c.rect(20 * mm, h - 22 * mm, w - 40 * mm, 1.2 * mm, stroke=0, fill=1)
        c.setFont("Helvetica-Bold", 15)
        c.drawString(20 * mm, h - 18 * mm, "ÍNDICE GENERAL DEL PROYECTO")
        c.setFillColor(dorado_corp)
        c.setFont("Helvetica-Bold", 8.5)
        c.drawRightString(w - 20 * mm, h - 17 * mm, proyecto.get("clave") or "")

        c.setFillColor(gris_texto)
        c.setFont("Helvetica", 8.5)
        proj_title = (proyecto.get("titulo_proyecto") or "").upper()
        c.drawString(20 * mm, h - 28 * mm, proj_title[:95] + ("..." if len(proj_title) > 95 else ""))

        # Cabecera tabla
        y_th = h - 40 * mm
        c.setFillColor(azul_corp)
        c.rect(20 * mm, y_th, w - 40 * mm, 8 * mm, stroke=0, fill=1)
        c.setFillColor(colors.white)
        c.setFont("Helvetica-Bold", 8.5)
        c.drawString(23 * mm, y_th + 2.6 * mm, "DOCUMENTO / ANEJO")
        c.drawRightString(w - 64 * mm, y_th + 2.6 * mm, "PÁG. INICIO")
        c.drawRightString(w - 42 * mm, y_th + 2.6 * mm, "PÁG. FIN")
        c.drawRightString(w - 23 * mm, y_th + 2.6 * mm, "N.º PÁGS.")
        return y_th - 7 * mm

    y = draw_header(1)
    pages_count = 1
    row_h = 7.2 * mm

    for idx, f in enumerate(filas):
        if y < 24 * mm:
            c.showPage()
            pages_count += 1
            y = draw_header(pages_count)

        if idx % 2 == 1:
            c.setFillColor(gris_fila)
            c.rect(20 * mm, y - 1.5 * mm, w - 40 * mm, row_h, stroke=0, fill=1)

        c.setStrokeColor(gris_borde)
        c.setLineWidth(0.4)
        c.line(20 * mm, y - 1.5 * mm, w - 20 * mm, y - 1.5 * mm)

        c.setFillColor(gris_texto)
        c.setFont("Helvetica-Bold" if not f.get("es_anejo") else "Helvetica", 9)
        titulo = str(f["titulo"])
        max_w = w - 108 * mm
        while c.stringWidth(titulo, "Helvetica", 9) > max_w and len(titulo) > 10:
            titulo = titulo[:-4] + "..."
        c.drawString(23 * mm, y + 0.8 * mm, titulo)

        c.setFont("Helvetica", 9)
        c.drawRightString(w - 64 * mm, y + 0.8 * mm, str(f["pag_inicio"]))
        c.drawRightString(w - 42 * mm, y + 0.8 * mm, str(f["pag_final"]))
        c.drawRightString(w - 23 * mm, y + 0.8 * mm, str(f["num_paginas"]))
        y -= row_h

    c.showPage()
    c.save()
    return pages_count


# ---------------------------------------------------------------------------
# Fase E: Unión, Marcadores, Foliado Inteligente, Marca de Agua y Compresión
# ---------------------------------------------------------------------------

def _describir_formato_pagina(width_pt: float, height_pt: float, rotate: int) -> str:
    """Devuelve etiqueta legible tipo A4-V, A3-H, etc."""
    if rotate in (90, 270):
        width_pt, height_pt = height_pt, width_pt
    orient = "H" if width_pt > height_pt else "V"
    w_mm = min(width_pt, height_pt) * 25.4 / 72.0
    h_mm = max(width_pt, height_pt) * 25.4 / 72.0
    tamanos = [
        ("A4", 210, 297),
        ("A3", 297, 420),
        ("A2", 420, 594),
        ("A1", 594, 841),
        ("A0", 841, 1189),
    ]
    etiqueta = f"{round(w_mm)}x{round(h_mm)}"
    for nombre, sw, sh in tamanos:
        if abs(w_mm - sw) <= 12 and abs(h_mm - sh) <= 12:
            etiqueta = nombre
            break
    return f"{etiqueta}-{orient}"


def _importar_marcadores_pdf(
    writer: PdfWriter,
    reader: PdfReader,
    parent_bookmark: Any,
    offset_pagina: int,
    max_depth: int = 2,
) -> None:
    """Importa marcadores Título 1 / Título 2 de un PDF exportado por Word."""
    try:
        outline = reader.outline
    except Exception:
        return

    def _walk(items, parent, depth):
        if depth > max_depth or not items:
            return
        last_bm = parent
        for item in items:
            if isinstance(item, list):
                _walk(item, last_bm, depth + 1)
            else:
                try:
                    title = getattr(item, "title", None) or str(item.get("/Title", ""))
                    page_idx = reader.get_destination_page_number(item)
                    if title and page_idx is not None and page_idx >= 0:
                        last_bm = writer.add_outline_item(
                            title=title.strip(),
                            page_number=offset_pagina + page_idx,
                            parent=parent,
                        )
                except Exception:
                    continue

    _walk(outline, parent_bookmark, 1)


def _crear_overlay_pagina(
    box_w: float,
    box_h: float,
    rotate: int,
    texto_folio: Optional[str],
    posicion_foliado: str,
    texto_marca_agua: Optional[str],
) -> PdfReader:
    """Crea un PDF de 1 página con el foliado y/o marca de agua adaptados al tamaño y rotación."""
    buf = io.BytesIO()
    # Trabajamos en dimensiones visuales (tras aplicar rotación)
    vis_w, vis_h = (box_h, box_w) if rotate in (90, 270) else (box_w, box_h)
    c = rl_canvas.Canvas(buf, pagesize=(vis_w, vis_h))

    if texto_marca_agua:
        c.saveState()
        c.translate(vis_w / 2.0, vis_h / 2.0)
        c.rotate(40)
        c.setFillColor(colors.Color(0.55, 0.55, 0.55, alpha=0.14))
        font_sz = max(36, min(vis_w, vis_h) * 0.11)
        c.setFont("Helvetica-Bold", font_sz)
        c.drawCentredString(0, -font_sz * 0.3, texto_marca_agua.upper())
        c.restoreState()

    if texto_folio:
        c.saveState()
        c.setFont("Helvetica", 8.5)
        c.setFillColor(colors.HexColor("#334155"))
        margen_x = 14 * mm
        margen_y = 9 * mm
        if posicion_foliado == "inferior_centro":
            c.drawCentredString(vis_w / 2.0, margen_y, texto_folio)
        elif posicion_foliado == "superior_derecha":
            c.drawRightString(vis_w - margen_x, vis_h - margen_y, texto_folio)
        else:  # inferior_derecha
            c.drawRightString(vis_w - margen_x, margen_y, texto_folio)
        c.restoreState()

    c.showPage()
    c.save()
    buf.seek(0)
    return PdfReader(buf)


def _estampar_overlay(page, overlay_page, rotate: int, box_x0: float, box_y0: float, box_w: float, box_h: float) -> None:
    """Superpone el overlay compensando CropBox/MediaBox y /Rotate."""
    if rotate == 90:
        tr = Transformation().rotate(90).translate(tx=box_x0 + box_w, ty=box_y0)
    elif rotate == 180:
        tr = Transformation().rotate(180).translate(tx=box_x0 + box_w, ty=box_y0 + box_h)
    elif rotate == 270:
        tr = Transformation().rotate(270).translate(tx=box_x0, ty=box_y0 + box_h)
    else:
        tr = Transformation().translate(tx=box_x0, ty=box_y0)
    page.merge_transformed_page(overlay_page, tr)


def generar_pdf_reducido(
    src_pdf: Path,
    dst_pdf: Path,
    dpi: int = 150,
    calidad_jpeg: int = 75,
) -> None:
    """Recompra imágenes incrustadas y comprime flujos para Sedes Electrónicas."""
    reader = PdfReader(str(src_pdf))
    writer = PdfWriter()
    writer.append(reader)

    max_px = max(600, int(dpi * 11.7))  # límite proporcional para A4/A3
    for page in writer.pages:
        try:
            for img_file in page.images:
                try:
                    pil_img = PILImage.open(io.BytesIO(img_file.data))
                    if pil_img.mode not in ("RGB", "L"):
                        pil_img = pil_img.convert("RGB")
                    if max(pil_img.size) > max_px:
                        pil_img.thumbnail((max_px, max_px), PILImage.Resampling.LANCZOS)
                    out_buf = io.BytesIO()
                    pil_img.save(out_buf, format="JPEG", quality=int(calidad_jpeg), optimize=True)
                    if len(out_buf.getvalue()) < len(img_file.data):
                        img_file.replace(PILImage.open(io.BytesIO(out_buf.getvalue())), quality=int(calidad_jpeg))
                except Exception:
                    continue
        except Exception:
            pass
        try:
            page.compress_content_streams()
        except Exception:
            pass

    if reader.metadata:
        writer.add_metadata(reader.metadata)
    with open(dst_pdf, "wb") as f:
        writer.write(f)


def dividir_pdf_en_tomos(
    src_pdf: Path,
    carpeta_salida: Path,
    nombre_base: str,
    bloques: List[BloqueResumen],
    max_mb: float,
) -> List[Path]:
    """Divide el PDF final en tomos si supera max_mb, cortando entre bloques completos."""
    if max_mb <= 0 or not src_pdf.exists():
        return []
    peso_total_mb = src_pdf.stat().st_size / (1024 * 1024)
    if peso_total_mb <= max_mb:
        return []

    reader = PdfReader(str(src_pdf))
    total_pages = len(reader.pages)
    if total_pages == 0:
        return []

    # Estimar qué páginas pertenecen a cada grupo de bloques
    grupos: List[Tuple[int, int]] = []  # (start_0based, end_0based_excl)
    cur_start = 0
    for b in bloques:
        if b.num_paginas <= 0:
            continue
        p0 = max(0, b.pag_inicial - 1)
        p1 = min(total_pages, b.pag_final)
        if p0 > cur_start:
            grupos.append((cur_start, p0))
        grupos.append((p0, p1))
        cur_start = p1
    if cur_start < total_pages:
        grupos.append((cur_start, total_pages))

    max_bytes = int(max_mb * 1024 * 1024 * 0.95)
    tomos: List[Path] = []
    tomo_idx = 1
    acc_ranges: List[Tuple[int, int]] = []

    def _escribir_tomo(ranges: List[Tuple[int, int]], idx_t: int) -> Path:
        w = PdfWriter()
        for a, b in ranges:
            for p_i in range(a, b):
                w.add_page(reader.pages[p_i])
        out_p = carpeta_salida / f"Tomo_{idx_t:02d}_{nombre_base}"
        with open(out_p, "wb") as f:
            w.write(f)
        return out_p

    for rng in grupos:
        acc_ranges.append(rng)
        # Medir tamaño tentativo en memoria
        tmp_w = PdfWriter()
        for a, b in acc_ranges:
            for p_i in range(a, b):
                tmp_w.add_page(reader.pages[p_i])
        buf = io.BytesIO()
        tmp_w.write(buf)
        if buf.tell() > max_bytes and len(acc_ranges) > 1:
            ultimo = acc_ranges.pop()
            tomos.append(_escribir_tomo(acc_ranges, tomo_idx))
            tomo_idx += 1
            acc_ranges = [ultimo]

    if acc_ranges:
        tomos.append(_escribir_tomo(acc_ranges, tomo_idx))

    return tomos


# ---------------------------------------------------------------------------
# Fase F: Informe de Entrega (Excel .xlsx + .txt)
# ---------------------------------------------------------------------------

def generar_excel_control(
    dst_xlsx: Path,
    bloques: List[BloqueResumen],
    issues: List[QAIssue],
    proyecto: Dict[str, Any],
) -> None:
    """Genera Control_Entrega_<PROYECTO>.xlsx con Resumen de Entrega y QA."""
    wb = openpyxl.Workbook()

    azul_hdr = PatternFill("solid", fgColor="0F3A60")
    gris_tot = PatternFill("solid", fgColor="E2E8F0")
    font_hdr = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    font_title = Font(name="Arial", size=13, bold=True, color="0F3A60")
    font_body = Font(name="Arial", size=10)
    font_bold = Font(name="Arial", size=10, bold=True)
    thin = Side(style="thin", color="CBD5E0")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # Pestaña 1: Resumen de Entrega
    ws1 = wb.active
    ws1.title = "Resumen de Entrega"
    ws1["A1"] = f"CONTROL DE ENTREGA — {proyecto.get('titulo_proyecto', 'PROYECTO')}"
    ws1["A1"].font = font_title
    ws1["A2"] = f"Municipio: {proyecto.get('municipio', '')} | Clave: {proyecto.get('clave', '')} | Fecha: {proyecto.get('fecha', '')}"
    ws1["A2"].font = Font(name="Arial", size=9, italic=True, color="4A5568")

    headers1 = [
        "Orden",
        "Archivo",
        "Título Marcador",
        "Portadilla",
        "Foliado",
        "Formatos Página",
        "Pág. Inicial",
        "Pág. Final",
        "N.º Páginas",
        "Peso Individual (MB)",
    ]
    row_hdr = 4
    for col_i, h_txt in enumerate(headers1, start=1):
        cell = ws1.cell(row=row_hdr, column=col_i, value=h_txt)
        cell.font = font_hdr
        cell.fill = azul_hdr
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    r = row_hdr + 1
    for b in bloques:
        vals = [
            b.orden,
            b.archivo,
            b.titulo_marcador,
            "Sí" if b.portadilla else "No",
            "Sí" if b.foliado else "No",
            b.formatos_pagina,
            b.pag_inicial,
            b.pag_final,
            b.num_paginas,
            round(b.peso_individual_mb, 2),
        ]
        for col_i, v in enumerate(vals, start=1):
            c = ws1.cell(row=r, column=col_i, value=v)
            c.font = font_body
            c.border = border
            if col_i in (1, 4, 5, 6, 7, 8, 9):
                c.alignment = Alignment(horizontal="center")
            elif col_i == 10:
                c.alignment = Alignment(horizontal="right")
                c.number_format = "0.00"
        r += 1

    # Fila TOTAL con fórmulas =SUM(...)
    first_data = row_hdr + 1
    last_data = max(r - 1, first_data)
    ws1.cell(row=r, column=1, value="TOTAL").font = font_bold
    ws1.cell(row=r, column=9, value=f"=SUM(I{first_data}:I{last_data})").font = font_bold
    ws1.cell(row=r, column=10, value=f"=SUM(J{first_data}:J{last_data})").font = font_bold
    ws1.cell(row=r, column=10).number_format = "0.00"
    for col_i in range(1, 11):
        c = ws1.cell(row=r, column=col_i)
        c.fill = gris_tot
        c.border = border

    widths1 = [8, 32, 36, 12, 10, 18, 12, 12, 13, 18]
    for idx_w, w_val in enumerate(widths1, start=1):
        ws1.column_dimensions[get_column_letter(idx_w)].width = w_val

    # Pestaña 2: Control de Calidad (QA)
    ws2 = wb.create_sheet("Control de Calidad (QA)")
    headers2 = ["Documento", "Severidad", "Tipo", "Detalle"]
    for col_i, h_txt in enumerate(headers2, start=1):
        c = ws2.cell(row=1, column=col_i, value=h_txt)
        c.font = font_hdr
        c.fill = azul_hdr
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border

    sev_fills = {
        "ERROR": PatternFill("solid", fgColor="FED7D7"),
        "AVISO": PatternFill("solid", fgColor="FEFCBF"),
        "INFO": PatternFill("solid", fgColor="C6F6D5"),
    }
    for r2, iss in enumerate(issues, start=2):
        for col_i, v in enumerate([iss.documento, iss.severidad, iss.tipo, iss.detalle], start=1):
            c = ws2.cell(row=r2, column=col_i, value=v)
            c.font = font_body
            c.border = border
            if col_i == 2:
                c.alignment = Alignment(horizontal="center")
                c.fill = sev_fills.get(iss.severidad, PatternFill())

    widths2 = [32, 12, 28, 75]
    for idx_w, w_val in enumerate(widths2, start=1):
        ws2.column_dimensions[get_column_letter(idx_w)].width = w_val

    wb.save(str(dst_xlsx))


def generar_informe_txt(
    dst_txt: Path,
    proyecto: Dict[str, Any],
    bloques: List[BloqueResumen],
    issues: List[QAIssue],
    archivos_generados: List[str],
) -> None:
    """Genera Informe_Cierre_<PROYECTO>.txt."""
    err_cnt = sum(1 for i in issues if i.severidad == "ERROR")
    aviso_cnt = sum(1 for i in issues if i.severidad == "AVISO")
    total_pags = sum(b.num_paginas for b in bloques)
    lines = [
        "=" * 78,
        "INFORME DE CIERRE DE PROYECTO — EMPAQUETADOR FINAL",
        "=" * 78,
        f"Proyecto  : {proyecto.get('titulo_proyecto', '')}",
        f"Municipio : {proyecto.get('municipio', '')}",
        f"Clave     : {proyecto.get('clave', '')}",
        f"Fecha     : {proyecto.get('fecha', '')}",
        f"Autor     : {proyecto.get('autor', '')}",
        f"Generado  : {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        "",
        f"Total bloques procesados : {len(bloques)}",
        f"Total páginas bloques    : {total_pags}",
        f"Resumen QA               : {err_cnt} ERROR(es), {aviso_cnt} AVISO(s)",
        "",
        "-" * 78,
        "DESGLOSE DE DOCUMENTOS Y ANEJOS",
        "-" * 78,
    ]
    for b in bloques:
        lines.append(
            f"{b.orden:02d}. {b.titulo_marcador} | Págs. {b.pag_inicial}-{b.pag_final} "
            f"({b.num_paginas} págs., {b.formatos_pagina}, {b.peso_individual_mb:.2f} MB)"
        )
    lines.extend(["", "-" * 78, "ARCHIVOS GENERADOS", "-" * 78])
    for ag in archivos_generados:
        lines.append(f"  - {ag}")

    lines.extend(["", "-" * 78, "INCIDENCIAS QA", "-" * 78])
    for iss in issues:
        lines.append(f"[{iss.severidad}] {iss.documento} | {iss.tipo}: {iss.detalle}")

    dst_txt.write_text("\n".join(lines), encoding="utf-8")


# ---------------------------------------------------------------------------
# Orquestador principal
# ---------------------------------------------------------------------------

def _resolver_ruta_doc(dcfg: Dict[str, Any], carpeta_entrada: Path) -> Path:
    ruta_raw = dcfg.get("ruta") or dcfg.get("archivo") or ""
    p = Path(ruta_raw)
    if p.is_absolute() or p.exists():
        return p
    return carpeta_entrada / p


def construir_config_desde_carpeta(carpeta_entrada: Path, carpeta_salida: Path) -> Dict[str, Any]:
    """Genera una configuración por defecto escaneando .docx y .pdf en carpeta_entrada."""
    archivos = sorted(
        [p for p in carpeta_entrada.iterdir() if p.is_file() and p.suffix.lower() in (".docx", ".pdf") and not p.name.startswith("~$")],
        key=lambda x: x.name.lower(),
    )
    documentos = []
    for p in archivos:
        excluir = es_excluido_por_defecto(p.name)
        portada = es_portada(p.name)
        documentos.append(
            {
                "archivo": p.name,
                "titulo_marcador": limpiar_nombre_marcador(p.name),
                "tipo": "PORTADA" if portada else ("PLANOS" if "plano" in normalizar_texto(p.name) else "DOCUMENTO"),
                "etiqueta_portadilla": "",
                "insertar_portadilla": not portada,
                "unificar_word": p.suffix.lower() == ".docx" and not portada,
                "unificar_cabecera_pie": False,
                "excluir_foliado": excluir,
            }
        )
    return {
        "proyecto": {
            "titulo_proyecto": "PROYECTO DE INGENIERÍA CIVIL",
            "municipio": "",
            "clave": "",
            "fecha": datetime.datetime.now().strftime("%B %Y"),
            "autor": "RABADÁN 17 — Ingeniería y Urbanismo",
            "asunto": "Documento Técnico de Proyecto",
            "nombre_archivo_final": "Proyecto_Final_Consolidado.pdf",
            "logo_estudio": "plantillas/empaquetador/logo_estudio.png",
            "escudo_municipal": "",
        },
        "opciones": {
            "carpeta_entrada": str(carpeta_entrada),
            "carpeta_salida": str(carpeta_salida),
            "fuente_estandar": "Arial",
            "tamano_fuente_pt": 11,
            "interlineado": 1.15,
            "insertar_indice_general": True,
            "posicion_foliado": "inferior_derecha",
            "marca_agua_borrador": False,
            "texto_marca_agua": "BORRADOR",
            "generar_reducido": True,
            "dpi_reducido": 150,
            "calidad_jpeg_reducido": 75,
            "dividir_por_mb": 0,
        },
        "documentos": documentos,
    }


def empaquetar_proyecto(
    config: Dict[str, Any],
    solo_qa: bool = False,
    progress_cb: Optional[Callable[[int, str], None]] = None,
) -> Dict[str, Any]:
    """Ejecuta el flujo completo (Fases A–F) o solo QA, devolviendo resultados y rutas."""
    proyecto = config.get("proyecto", {})
    opciones = config.get("opciones", {})
    carpeta_entrada = Path(opciones.get("carpeta_entrada") or "entrada/cierre_proyecto")
    carpeta_salida = Path(opciones.get("carpeta_salida") or "salidas/Proyecto_Final")
    carpeta_pdfs_ind = carpeta_salida / "pdfs_individuales"
    carpeta_salida.mkdir(parents=True, exist_ok=True)
    carpeta_pdfs_ind.mkdir(parents=True, exist_ok=True)

    # Fase A: QA
    if progress_cb:
        progress_cb(5, "Fase A: Ejecutando Control de Calidad (QA)...")
    issues = ejecutar_qa(config, progress_cb=lambda p, m: progress_cb(5 + int(p * 0.15), m) if progress_cb else None)

    if solo_qa:
        return {
            "solo_qa": True,
            "issues": [asdict(i) for i in issues],
            "bloques": [],
            "archivos_generados": [],
            "carpeta_salida": str(carpeta_salida.resolve()),
        }

    docs_cfg = config.get("documentos", [])
    if not docs_cfg:
        raise ValueError("No hay documentos configurados para empaquetar.")

    fuente = opciones.get("fuente_estandar", "Arial")
    tamano_pt = float(opciones.get("tamano_fuente_pt", 11))
    interlineado = float(opciones.get("interlineado", 1.15))
    titulo_proyecto = proyecto.get("titulo_proyecto", "")

    archivos_generados: List[str] = []

    with tempfile.TemporaryDirectory(prefix="empaquetador_") as tmp_str:
        tmp_dir = Path(tmp_str)
        tmp_word_dir = tmp_dir / "word"
        tmp_portadillas_dir = tmp_dir / "portadillas"
        tmp_word_dir.mkdir(parents=True, exist_ok=True)
        tmp_portadillas_dir.mkdir(parents=True, exist_ok=True)

        # Fase B: Unificación Word sobre copias temporales
        if progress_cb:
            progress_cb(22, "Fase B: Preparando y unificando copias Word...")
        tareas_word: List[Tuple[Path, Path, str]] = []
        pdf_por_indice: Dict[int, Path] = {}

        for idx, dcfg in enumerate(docs_cfg):
            ruta = _resolver_ruta_doc(dcfg, carpeta_entrada)
            if not ruta.exists():
                continue
            ext = ruta.suffix.lower()
            titulo_m = dcfg.get("titulo_marcador") or limpiar_nombre_marcador(ruta.name)
            if ext == ".docx":
                tmp_docx = tmp_word_dir / f"{idx:03d}_{ruta.name}"
                if dcfg.get("unificar_word", False):
                    unificar_formato_docx(
                        src_path=ruta,
                        dst_path=tmp_docx,
                        fuente=fuente,
                        tamano_pt=tamano_pt,
                        interlineado=interlineado,
                        unificar_cabecera_pie=bool(dcfg.get("unificar_cabecera_pie", False)),
                        titulo_proyecto=titulo_proyecto,
                        titulo_anejo=titulo_m,
                    )
                else:
                    shutil.copy2(ruta, tmp_docx)
                out_pdf = carpeta_pdfs_ind / f"{idx:02d}_{ruta.stem}.pdf"
                tareas_word.append((tmp_docx, out_pdf, ruta.name))
                pdf_por_indice[idx] = out_pdf
            elif ext == ".pdf":
                out_pdf = carpeta_pdfs_ind / f"{idx:02d}_{ruta.stem}.pdf"
                shutil.copy2(ruta, out_pdf)
                pdf_por_indice[idx] = out_pdf

        # Fase C: Word COM
        if tareas_word:
            if progress_cb:
                progress_cb(30, f"Fase C: Actualizando índices y exportando {len(tareas_word)} DOCX vía Word COM...")
            com_issues = exportar_docx_con_word_com(
                tareas_word,
                progress_cb=lambda p, m: progress_cb(30 + int(p * 0.30), m) if progress_cb else None,
            )
            issues.extend(com_issues)

        # Fase D: Portadillas e Índice General (2 pasadas para paginación exacta)
        if progress_cb:
            progress_cb(62, "Fase D: Generando portadillas separadoras...")

        # Preparar datos de cada bloque
        bloques_prep: List[Dict[str, Any]] = []
        for idx, dcfg in enumerate(docs_cfg):
            pdf_p = pdf_por_indice.get(idx)
            if not pdf_p or not pdf_p.exists():
                continue
            reader = PdfReader(str(pdf_p))
            n_doc_pages = len(reader.pages)
            formatos = set()
            for pg in reader.pages:
                mb = pg.cropbox or pg.mediabox
                rot = int(pg.get("/Rotate", 0) or 0) % 360
                formatos.add(_describir_formato_pagina(float(mb.width), float(mb.height), rot))

            titulo_m = dcfg.get("titulo_marcador") or limpiar_nombre_marcador(dcfg.get("archivo", ""))
            usar_portadilla = bool(dcfg.get("insertar_portadilla", False))
            portadilla_pdf: Optional[Path] = None
            if usar_portadilla:
                portadilla_pdf = tmp_portadillas_dir / f"portadilla_{idx:03d}.pdf"
                generar_portadilla_pdf(
                    dst_path=portadilla_pdf,
                    etiqueta=inferir_etiqueta_portadilla(dcfg),
                    titulo=titulo_m,
                    proyecto=proyecto,
                )

            bloques_prep.append(
                {
                    "idx": idx,
                    "dcfg": dcfg,
                    "titulo": titulo_m,
                    "pdf_path": pdf_p,
                    "portadilla_pdf": portadilla_pdf,
                    "n_doc_pages": n_doc_pages,
                    "formatos": " / ".join(sorted(formatos)) or "A4-V",
                    "peso_mb": pdf_p.stat().st_size / (1024 * 1024),
                    "es_portada": es_portada(dcfg.get("archivo", ""), titulo_m, dcfg.get("tipo", "")),
                    "excluir_foliado": bool(dcfg.get("excluir_foliado", False)),
                }
            )

        if not bloques_prep:
            raise RuntimeError("No se generó ningún PDF válido para unir.")

        insertar_indice = bool(opciones.get("insertar_indice_general", True))
        # Determinar dónde va el Índice General (justo detrás de la portada si existe)
        tiene_portada = bloques_prep[0]["es_portada"]
        indice_insert_after = 0 if tiene_portada else -1

        def _calcular_paginacion(offset_indice: int) -> Tuple[List[Dict[str, Any]], List[BloqueResumen]]:
            cur_p = 1
            filas_idx: List[Dict[str, Any]] = []
            res_list: List[BloqueResumen] = []
            for b_i, bp in enumerate(bloques_prep):
                if b_i == 0 and indice_insert_after == -1:
                    cur_p += offset_indice
                n_port = 1 if bp["portadilla_pdf"] else 0
                p_ini = cur_p
                p_fin = cur_p + n_port + bp["n_doc_pages"] - 1
                total_b = n_port + bp["n_doc_pages"]
                filas_idx.append(
                    {
                        "titulo": bp["titulo"],
                        "pag_inicio": p_ini,
                        "pag_final": p_fin,
                        "num_paginas": total_b,
                        "es_anejo": "anejo" in normalizar_texto(bp["titulo"]),
                    }
                )
                res_list.append(
                    BloqueResumen(
                        orden=b_i + 1,
                        archivo=Path(bp["dcfg"].get("archivo", "")).name or bp["pdf_path"].name,
                        titulo_marcador=bp["titulo"],
                        portadilla=bool(bp["portadilla_pdf"]),
                        foliado=not bp["excluir_foliado"],
                        formatos_pagina=bp["formatos"],
                        pag_inicial=p_ini,
                        pag_final=p_fin,
                        num_paginas=total_b,
                        peso_individual_mb=bp["peso_mb"],
                        pdf_path=str(bp["pdf_path"]),
                        es_portada_general=bp["es_portada"],
                    )
                )
                cur_p = p_fin + 1
                if b_i == indice_insert_after:
                    cur_p += offset_indice
            return filas_idx, res_list

        indice_pdf: Optional[Path] = None
        n_indice_pages = 0
        if insertar_indice:
            indice_pdf = tmp_dir / "indice_general.pdf"
            filas_pass1, _ = _calcular_paginacion(0)
            n_indice_pages = generar_indice_general_pdf(indice_pdf, filas_pass1, proyecto)
            filas_pass2, bloques_resumen = _calcular_paginacion(n_indice_pages)
            n_indice_pages2 = generar_indice_general_pdf(indice_pdf, filas_pass2, proyecto)
            if n_indice_pages2 != n_indice_pages:
                filas_pass3, bloques_resumen = _calcular_paginacion(n_indice_pages2)
                generar_indice_general_pdf(indice_pdf, filas_pass3, proyecto)
        else:
            _, bloques_resumen = _calcular_paginacion(0)

        # Fase E: Unión, Marcadores, Foliado y Marca de Agua
        if progress_cb:
            progress_cb(70, "Fase E: Uniendo PDFs, marcadores clicables y foliado...")

        writer = PdfWriter()
        # Lista de metadatos por página: (es_foliada, es_portada_o_portadilla)
        page_flags: List[Tuple[bool, bool]] = []

        def _append_pdf_pages(path_pdf: Path, foliada: bool, es_separador: bool) -> int:
            r = PdfReader(str(path_pdf))
            start_idx = len(writer.pages)
            for pg in r.pages:
                writer.add_page(pg)
                page_flags.append((foliada, es_separador))
            return start_idx

        if indice_pdf and indice_insert_after == -1:
            idx_start = _append_pdf_pages(indice_pdf, foliada=False, es_separador=True)
            writer.add_outline_item(title="Índice General", page_number=idx_start)

        for b_i, bp in enumerate(bloques_prep):
            root_start: Optional[int] = None
            if bp["portadilla_pdf"]:
                root_start = _append_pdf_pages(bp["portadilla_pdf"], foliada=False, es_separador=True)

            doc_start = _append_pdf_pages(
                bp["pdf_path"],
                foliada=not bp["excluir_foliado"] and not bp["es_portada"],
                es_separador=bp["es_portada"],
            )
            if root_start is None:
                root_start = doc_start

            bm_root = writer.add_outline_item(title=bp["titulo"], page_number=root_start)
            doc_reader = PdfReader(str(bp["pdf_path"]))
            _importar_marcadores_pdf(writer, doc_reader, bm_root, doc_start, max_depth=2)

            if indice_pdf and b_i == indice_insert_after:
                idx_start = _append_pdf_pages(indice_pdf, foliada=False, es_separador=True)
                writer.add_outline_item(title="Índice General", page_number=idx_start)

        # Estampar foliado y marca de agua
        total_pages = len(writer.pages)
        posicion_foliado = opciones.get("posicion_foliado", "inferior_derecha")
        marca_agua = opciones.get("texto_marca_agua", "BORRADOR") if opciones.get("marca_agua_borrador", False) else None

        for p_idx, page in enumerate(writer.pages):
            foliada, es_sep = page_flags[p_idx]
            texto_folio = f"Pág. {p_idx + 1} de {total_pages}" if foliada else None
            texto_wm = marca_agua if (marca_agua and not es_sep) else None
            if texto_folio or texto_wm:
                mb = page.cropbox or page.mediabox
                rot = int(page.get("/Rotate", 0) or 0) % 360
                ov_reader = _crear_overlay_pagina(
                    box_w=float(mb.width),
                    box_h=float(mb.height),
                    rotate=rot,
                    texto_folio=texto_folio,
                    posicion_foliado=posicion_foliado,
                    texto_marca_agua=texto_wm,
                )
                _estampar_overlay(
                    page,
                    ov_reader.pages[0],
                    rot,
                    float(mb.left),
                    float(mb.bottom),
                    float(mb.width),
                    float(mb.height),
                )

        # Metadatos PDF
        fecha_meta = datetime.datetime.now().strftime("D:%Y%m%d%H%M%S")
        writer.add_metadata(
            {
                "/Title": proyecto.get("titulo_proyecto", "Proyecto Final"),
                "/Author": proyecto.get("autor", "RABADÁN 17 — Ingeniería y Urbanismo"),
                "/Subject": proyecto.get("asunto", "Documento Técnico de Proyecto"),
                "/Creator": "Empaquetador Final de Memorias y Anejos",
                "/CreationDate": fecha_meta,
            }
        )

        nombre_final = proyecto.get("nombre_archivo_final") or "Proyecto_Final_Consolidado.pdf"
        if not nombre_final.lower().endswith(".pdf"):
            nombre_final += ".pdf"
        ruta_pdf_final = carpeta_salida / nombre_final
        with open(ruta_pdf_final, "wb") as f:
            writer.write(f)
        archivos_generados.append(str(ruta_pdf_final))

        # Copia reducida
        if opciones.get("generar_reducido", False):
            if progress_cb:
                progress_cb(85, "Fase E: Generando copia reducida para Sede Electrónica...")
            ruta_reducido = carpeta_salida / f"{ruta_pdf_final.stem}_reducido.pdf"
            generar_pdf_reducido(
                ruta_pdf_final,
                ruta_reducido,
                dpi=int(opciones.get("dpi_reducido", 150)),
                calidad_jpeg=int(opciones.get("calidad_jpeg_reducido", 75)),
            )
            archivos_generados.append(str(ruta_reducido))

        # Dividir en Tomos si supera MB
        dividir_mb = float(opciones.get("dividir_por_mb", 0) or 0)
        if dividir_mb > 0:
            if progress_cb:
                progress_cb(90, f"Fase E: Comprobando división en tomos (>{dividir_mb} MB)...")
            tomos = dividir_pdf_en_tomos(
                ruta_pdf_final,
                carpeta_salida,
                nombre_final,
                bloques_resumen,
                dividir_mb,
            )
            for t in tomos:
                archivos_generados.append(str(t))

        # Fase F: Excel y TXT
        if progress_cb:
            progress_cb(95, "Fase F: Generando Excel de control e informe de cierre...")
        slug_proj = slug_seguro(proyecto.get("clave") or proyecto.get("titulo_proyecto") or "PROYECTO")
        ruta_xlsx = carpeta_salida / f"Control_Entrega_{slug_proj}.xlsx"
        ruta_txt = carpeta_salida / f"Informe_Cierre_{slug_proj}.txt"
        generar_excel_control(ruta_xlsx, bloques_resumen, issues, proyecto)
        archivos_generados.extend([str(ruta_xlsx), str(ruta_txt)])
        generar_informe_txt(ruta_txt, proyecto, bloques_resumen, issues, archivos_generados)

    if progress_cb:
        progress_cb(100, "Empaquetado completado correctamente.")

    return {
        "solo_qa": False,
        "issues": [asdict(i) for i in issues],
        "bloques": [asdict(b) for b in bloques_resumen],
        "archivos_generados": archivos_generados,
        "carpeta_salida": str(carpeta_salida.resolve()),
        "excel_control": str(ruta_xlsx.resolve()),
        "informe_txt": str(ruta_txt.resolve()),
        "pdf_final": str(ruta_pdf_final.resolve()),
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Empaquetador Final de Memorias y Anejos (Ingeniería Civil).")
    parser.add_argument("--config", type=Path, help="Ruta al archivo orden_proyecto.json")
    parser.add_argument("--entrada", type=Path, default=Path("entrada/cierre_proyecto"), help="Carpeta de entrada")
    parser.add_argument("--salida", type=Path, default=Path("salidas/Proyecto_Final"), help="Carpeta de salida")
    parser.add_argument("--solo-qa", action="store_true", help="Ejecutar únicamente el Control de Calidad (Fase A)")
    parser.add_argument("--titulo", type=str, help="Sobrescribir título del proyecto")
    args = parser.parse_args()

    if args.config and args.config.exists():
        config = json.loads(args.config.read_text(encoding="utf-8"))
    else:
        if not args.entrada.exists():
            raise FileNotFoundError(f"No existe la carpeta de entrada: {args.entrada}")
        config = construir_config_desde_carpeta(args.entrada, args.salida)

    if args.titulo:
        config.setdefault("proyecto", {})["titulo_proyecto"] = args.titulo

    def _cli_progress(pct: int, msg: str) -> None:
        print(f"[{pct:3d}%] {msg}")

    res = empaquetar_proyecto(config, solo_qa=args.solo_qa, progress_cb=_cli_progress)
    print("\nResumen:")
    print(f"  Incidencias QA : {len(res['issues'])}")
    if not args.solo_qa:
        print(f"  Bloques        : {len(res['bloques'])}")
        for ag in res["archivos_generados"]:
            print(f"  + {ag}")
    else:
        for iss in res["issues"]:
            print(f"  [{iss['severidad']}] {iss['documento']} | {iss['tipo']}: {iss['detalle']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
