#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
generar_climatologia.py
-----------------------
Rellena automáticamente la plantilla Excel del Anejo 3 de Climatología
(Datos_Climatologicos_Anejo3.xlsx) y la plantilla Word
(Climatologia_Tablas.docx) a partir de los 3 archivos TXT (JSON)
descargados de AEMET OpenData:
  - Mensuales.txt
  - Precipitacion extremos.txt
  - Temperatura extremos.txt

Estructura recomendada en el repositorio:
  ├── scripts/generar_climatologia.py
  ├── plantillas/
  │   ├── Datos_Climatologicos_Anejo3.xlsx
  │   └── Climatologia_Tablas.docx
  ├── entrada/
  │   └── climatologia/
  │       ├── Mensuales.txt
  │       ├── Precipitacion extremos.txt
  │       └── Temperatura extremos.txt
  └── salidas/
      └── Anejo Climatologia/
          ├── Datos_Climatologicos_<INDICATIVO>_<AÑO>.xlsx
          └── Climatologia_Tablas_<INDICATIVO>_<AÑO>.docx

(Si prefieres dejar los archivos en la misma carpeta que el script, también los detecta automáticamente.)
"""

import argparse
import json
import re
import zipfile
from pathlib import Path
from docx import Document
from lxml import etree
import openpyxl


BASE_DIR = Path(__file__).resolve().parent
ROOT_DIR = BASE_DIR.parent if BASE_DIR.name == "scripts" else BASE_DIR

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def localizar_archivo(nombre: str, carpetas_busqueda: list[Path]) -> Path:
    """Busca un archivo en una lista ordenada de carpetas (insensible a mayúsculas)."""
    objetivo = nombre.lower()
    for carpeta in carpetas_busqueda:
        if not carpeta.exists() or not carpeta.is_dir():
            continue
        directo = carpeta / nombre
        if directo.exists():
            return directo
        for item in carpeta.iterdir():
            if item.is_file() and item.name.lower() == objetivo:
                return item
    rutas_txt = "\n  - ".join(str(c) for c in carpetas_busqueda)
    raise FileNotFoundError(
        f"No se encontró '{nombre}'. Se buscó en:\n  - {rutas_txt}"
    )


def leer_json_aemet(ruta: Path):
    """Lee un archivo TXT en formato JSON de AEMET probando UTF-8 y Latin-1."""
    for enc in ("utf-8-sig", "utf-8", "latin-1"):
        try:
            return json.loads(ruta.read_text(encoding=enc))
        except UnicodeDecodeError:
            continue
    raise ValueError(f"No se pudo decodificar el archivo: {ruta}")


def parse_valor(val, dividir_entre_10: bool = False, como_entero: bool = False):
    """Convierte valores de texto de AEMET a número (maneja 'IP', vacíos, comas)."""
    if val is None:
        return None
    txt = str(val).strip().upper()
    if txt in ("", "--", "VARIOS", "NULL", "NONE"):
        return None
    if txt == "IP":  # Inapreciable (< 0,1 mm)
        return 0 if como_entero else 0.0
    txt = txt.replace(",", ".")
    num = float(txt)
    if dividir_entre_10:
        num = round(num / 10.0, 2)
    return int(round(num)) if como_entero else num


def formatear_nombre_estacion(nombre: str) -> str:
    """Convierte 'GRAN CANARIA AEROPUERTO' a 'Gran Canaria Aeropuerto'."""
    if not nombre:
        return ""
    palabras_minus = {"de", "del", "la", "las", "el", "los", "y", "en"}
    partes = nombre.strip().lower().split()
    resultado = []
    for i, p in enumerate(partes):
        if i > 0 and p in palabras_minus:
            resultado.append(p)
        else:
            resultado.append(p.capitalize())
    return " ".join(resultado)


def rellenar_excel(
    ruta_plantilla: Path,
    ruta_mensuales: Path,
    ruta_prec_ext: Path,
    ruta_temp_ext: Path,
    ruta_salida: Path | None = None,
    latitud: str | None = None,
    longitud: str | None = None,
    altitud: int | None = None,
    municipio: str | None = None,
) -> Path:
    mensuales = leer_json_aemet(ruta_mensuales)
    prec_ext = leer_json_aemet(ruta_prec_ext)
    temp_ext = leer_json_aemet(ruta_temp_ext)

    # 1. Extraer metadatos de la estación y año de referencia
    indicativo = (
        prec_ext.get("indicativo")
        or temp_ext.get("indicativo")
        or (mensuales[0].get("indicativo") if mensuales else "")
    )
    nombre_raw = prec_ext.get("nombre") or temp_ext.get("nombre") or ""
    nombre_estacion = formatear_nombre_estacion(nombre_raw)

    # Procesar datos mensuales (ignorar mes 13 = resumen anual)
    p_mes = [None] * 12
    dias_lluvia = [None] * 12
    anio_ref = None

    for reg in mensuales:
        fecha = str(reg.get("fecha", "")).strip()
        if "-" not in fecha:
            continue
        anio_str, mes_str = fecha.split("-", 1)
        if not (anio_str.isdigit() and mes_str.isdigit()):
            continue
        mes = int(mes_str)
        if 1 <= mes <= 12:
            anio_ref = int(anio_str)
            p_mes[mes - 1] = parse_valor(reg.get("p_mes"), dividir_entre_10=False)
            dias_lluvia[mes - 1] = parse_valor(reg.get("np_001"), como_entero=True)

    # 2. Extremos de precipitación (AEMET entrega precMaxMen en décimas de mm)
    prec_max_men = [
        parse_valor(v, dividir_entre_10=True)
        for v in prec_ext.get("precMaxMen", [])[:12]
    ]
    anio_prec_max = [
        parse_valor(v, como_entero=True)
        for v in prec_ext.get("anioMaxMen", [])[:12]
    ]

    # 3. Extremos de temperatura (AEMET entrega temperaturas en décimas de °C)
    t_min_abs = [parse_valor(v, dividir_entre_10=True) for v in temp_ext.get("temMin", [])[:12]]
    anio_t_min = [parse_valor(v, como_entero=True) for v in temp_ext.get("anioMin", [])[:12]]

    t_max_abs = [parse_valor(v, dividir_entre_10=True) for v in temp_ext.get("temMax", [])[:12]]
    anio_t_max = [parse_valor(v, como_entero=True) for v in temp_ext.get("anioMax", [])[:12]]

    t_med_min = [parse_valor(v, dividir_entre_10=True) for v in temp_ext.get("temMedMin", [])[:12]]
    anio_t_med_min = [parse_valor(v, como_entero=True) for v in temp_ext.get("anioMedMin", [])[:12]]

    t_med_max = [parse_valor(v, dividir_entre_10=True) for v in temp_ext.get("temMedMax", [])[:12]]
    anio_t_med_max = [parse_valor(v, como_entero=True) for v in temp_ext.get("anioMedMax", [])[:12]]

    # 4. Cargar plantilla Excel conservando estilos, fórmulas y gráficos
    wb = openpyxl.load_workbook(ruta_plantilla)

    # --- Hoja 1: Estación y Resumen ---
    ws1 = wb["1. Estación y Resumen"]
    if indicativo:
        ws1["B9"] = indicativo
    if nombre_estacion:
        ws1["C9"] = nombre_estacion
    if latitud is not None:
        ws1["D9"] = latitud
    if longitud is not None:
        ws1["E9"] = longitud
    if altitud is not None:
        ws1["F9"] = altitud
    if municipio is not None:
        ws1["G9"] = municipio
    if anio_ref is not None:
        ws1["D11"] = anio_ref

    def escribir_fila_mensual(ws, fila: int, valores: list):
        for idx, val in enumerate(valores[:12]):
            ws.cell(row=fila, column=3 + idx, value=val)  # Columnas C..N

    # --- Hoja 2: Precipitaciones ---
    ws2 = wb["2. Precipitaciones"]
    escribir_fila_mensual(ws2, 7, p_mes)           # Tabla 2: Precipitación mensual (mm)
    escribir_fila_mensual(ws2, 33, prec_max_men)   # Tabla 3: Precipitación máx. histórica (mm)
    escribir_fila_mensual(ws2, 34, anio_prec_max)  # Tabla 3: Año

    # --- Hoja 3: Días de Lluvia ---
    ws3 = wb["3. Días de Lluvia"]
    escribir_fila_mensual(ws3, 7, dias_lluvia)     # Tabla 4: Días de lluvia >= 0,1 mm

    # --- Hoja 4: Temp. Absolutas ---
    ws4 = wb["4. Temp. Absolutas"]
    escribir_fila_mensual(ws4, 7, t_min_abs)       # Tabla 5: T mín. absoluta (°C)
    escribir_fila_mensual(ws4, 8, anio_t_min)      # Tabla 5: Año
    escribir_fila_mensual(ws4, 34, t_max_abs)      # Tabla 6: T máx. absoluta (°C)
    escribir_fila_mensual(ws4, 35, anio_t_max)     # Tabla 6: Año

    # --- Hoja 5: Temp. Medias ---
    ws5 = wb["5. Temp. Medias"]
    escribir_fila_mensual(ws5, 7, t_med_min)       # Tabla 7: T media mínima (°C)
    escribir_fila_mensual(ws5, 8, anio_t_med_min)  # Tabla 7: Año
    escribir_fila_mensual(ws5, 34, t_med_max)      # Tabla 8: T media máxima (°C)
    escribir_fila_mensual(ws5, 35, anio_t_med_max) # Tabla 8: Año

    # 5. Guardar en salidas/Anejo Climatologia/ (crea la carpeta si no existe)
    if ruta_salida is None:
        carpeta_salida = ROOT_DIR / "salidas" / "Anejo Climatologia"
        carpeta_salida.mkdir(parents=True, exist_ok=True)
        sufijo_anio = f"_{anio_ref}" if anio_ref else ""
        ruta_salida = carpeta_salida / f"Datos_Climatologicos_{indicativo or 'AEMET'}{sufijo_anio}.xlsx"
    else:
        ruta_salida.parent.mkdir(parents=True, exist_ok=True)

    wb.save(ruta_salida)

    # Resumen y paquete de datos compartidos para el Word
    validos_p = [v for v in p_mes if v is not None]
    validos_prec_max = [v for v in prec_max_men if v is not None]
    validos_dias = [v for v in dias_lluvia if v is not None]
    validos_t_min = [v for v in t_min_abs if v is not None]
    validos_t_max = [v for v in t_max_abs if v is not None]
    validos_t_med_min = [v for v in t_med_min if v is not None]
    validos_t_med_max = [v for v in t_med_max if v is not None]

    total_p = sum(validos_p)
    media_p = total_p / len(validos_p) if validos_p else 0.0
    max_prec_hist = max(validos_prec_max) if validos_prec_max else 0.0
    total_dias = sum(validos_dias)
    media_dias = total_dias / len(validos_dias) if validos_dias else 0.0
    min_t_abs = min(validos_t_min) if validos_t_min else 0.0
    max_t_abs = max(validos_t_max) if validos_t_max else 0.0
    media_t_med_min = round(sum(validos_t_med_min) / len(validos_t_med_min), 1) if validos_t_med_min else 0.0
    min_t_med_min = min(validos_t_med_min) if validos_t_med_min else 0.0
    media_t_med_max = round(sum(validos_t_med_max) / len(validos_t_med_max), 1) if validos_t_med_max else 0.0
    max_t_med_max = max(validos_t_med_max) if validos_t_med_max else 0.0

    # Semisuma de las medias anuales de Tablas 7 y 8 (1 decimal)
    t_media = (media_t_med_min + media_t_med_max) / 2.0
    i_martonne = total_p / (t_media + 10.0) if (t_media + 10.0) != 0 else 0.0
    i_dantin = (100.0 * t_media) / total_p if total_p != 0 else 0.0

    print("=" * 60)
    print(f"OK -> Excel generado en: {ruta_salida}")
    print(f"  Estación : {indicativo} - {nombre_estacion} (Año {anio_ref})")
    print(f"  Tabla 2  : Precipitación anual = {total_p:.2f} mm (media {media_p:.2f} mm/mes)")
    print(f"  Tabla 3  : Máxima mensual histórica = {max_prec_hist:.1f} mm")
    print(f"  Tabla 4  : Total días de lluvia = {total_dias} días (media {media_dias:.1f} días/mes)")
    print(f"  Tabla 5  : T mín. absoluta = {min_t_abs:.1f} °C")
    print(f"  Tabla 6  : T máx. absoluta = {max_t_abs:.1f} °C")
    print(f"  Tabla 7  : T media mínima (mín/med) = {min_t_med_min:.1f} / {media_t_med_min:.1f} °C")
    print(f"  Tabla 8  : T media máxima (máx/med) = {max_t_med_max:.1f} / {media_t_med_max:.1f} °C")
    print(f"  Índices  : T={t_media:.2f} °C | Martonne={i_martonne:.2f} | Dantín-Revenga={i_dantin:.2f}")
    print("=" * 60)

    datos = {
        "indicativo": indicativo,
        "nombre_estacion": nombre_estacion,
        "anio_ref": anio_ref,
        "latitud": latitud,
        "longitud": longitud,
        "altitud": altitud,
        "municipio": municipio,
        "p_mes": p_mes,
        "total_p": total_p,
        "media_p": media_p,
        "prec_max_men": prec_max_men,
        "max_prec_hist": max_prec_hist,
        "anio_prec_max": anio_prec_max,
        "dias_lluvia": dias_lluvia,
        "total_dias": total_dias,
        "media_dias": media_dias,
        "t_min_abs": t_min_abs,
        "min_t_abs": min_t_abs,
        "anio_t_min": anio_t_min,
        "t_max_abs": t_max_abs,
        "max_t_abs": max_t_abs,
        "anio_t_max": anio_t_max,
        "t_med_min": t_med_min,
        "media_t_med_min": media_t_med_min,
        "min_t_med_min": min_t_med_min,
        "anio_t_med_min": anio_t_med_min,
        "t_med_max": t_med_max,
        "media_t_med_max": media_t_med_max,
        "max_t_med_max": max_t_med_max,
        "anio_t_med_max": anio_t_med_max,
        "t_media": t_media,
        "i_martonne": i_martonne,
        "i_dantin": i_dantin,
    }
    return ruta_salida, datos


def fmt_es(val, decimales: int = 1) -> str:
    """Formatea un número con coma decimal española."""
    if val is None:
        return "—"
    if decimales == 0:
        return f"{int(round(val))}"
    return f"{val:.{decimales}f}".replace(".", ",")


def fmt_anio(val) -> str:
    return str(int(val)) if val is not None else "—"


def fmt_xml_num(val) -> str:
    """Formatea un número con punto decimal limpio para cachés de gráficos OOXML."""
    if isinstance(val, int):
        return str(val)
    return f"{val:.2f}".rstrip("0").rstrip(".")


def clasificar_martonne(i_val: float) -> tuple[str, str]:
    """Clasificación climática según el Índice de Aridez de Martonne."""
    if i_val < 5:
        return "desértico", "I < 5"
    if i_val < 10:
        return "árido/semiárido", "5 ≤ I < 10"
    if i_val < 20:
        return "semiárido", "10 ≤ I < 20"
    if i_val < 30:
        return "subhúmedo", "20 ≤ I < 30"
    return "húmedo", "I ≥ 30"


def clasificar_dantin(i_val: float) -> tuple[str, str]:
    """Clasificación climática según el Índice Termopluviométrico de Dantín-Revenga."""
    if i_val > 6:
        return "árido/desértico", "> 6"
    if i_val >= 3:
        return "árido", "3 ≤ I_DR ≤ 6"
    if i_val >= 2:
        return "semiárido", "2 ≤ I_DR < 3"
    return "húmedo", "< 2"


def set_cell_text(cell, texto: str) -> None:
    """Actualiza el texto del primer run de la celda conservando su formato."""
    p = cell.paragraphs[0]
    if p.runs:
        p.runs[0].text = texto
        for run in p.runs[1:]:
            run.text = ""
    else:
        p.add_run(texto)


def _grupos_t_directos(p_elem) -> list[list]:
    """Agrupa elementos <w:t> de runs directos contiguos sin cruzar fldSimple, oMath ni tabs."""
    grupos: list[list] = []
    actual: list = []
    tag_r = f"{{{W_NS}}}r"
    tag_t = f"{{{W_NS}}}t"
    tag_tab = f"{{{W_NS}}}tab"
    tag_br = f"{{{W_NS}}}br"
    ignorar = {f"{{{W_NS}}}bookmarkStart", f"{{{W_NS}}}bookmarkEnd"}

    for child in p_elem:
        if child.tag in ignorar:
            continue
        if child.tag != tag_r:
            if actual:
                grupos.append(actual)
                actual = []
            continue
        # Si el run contiene tab/salto de línea, cerramos el grupo para no alterar estructura
        if any(sub.tag in (tag_tab, tag_br) for sub in child):
            if actual:
                grupos.append(actual)
                actual = []
            continue
        ts = [sub for sub in child if sub.tag == tag_t]
        if not ts:
            continue
        actual.extend(ts)

    if actual:
        grupos.append(actual)
    return grupos


def _set_wt_text(t_el, texto: str) -> None:
    t_el.text = texto
    if texto != texto.strip():
        t_el.set(XML_SPACE, "preserve")
    elif XML_SPACE in t_el.attrib:
        del t_el.attrib[XML_SPACE]


def reemplazar_en_runs_directos(p_elem, patron: str | re.Pattern, reemplazo: str) -> bool:
    """Aplica regex sobre grupos contiguos de <w:t> directos sin tocar fldSimple ni oMath."""
    regex = re.compile(patron) if isinstance(patron, str) else patron
    hubo_cambio = False

    for grupo in _grupos_t_directos(p_elem):
        spans = []
        pos = 0
        partes = []
        for t_el in grupo:
            txt = t_el.text or ""
            spans.append((t_el, pos, pos + len(txt)))
            partes.append(txt)
            pos += len(txt)
        completo = "".join(partes)

        matches = list(regex.finditer(completo))
        if not matches:
            continue

        for m in reversed(matches):
            inicio, fin = m.span()
            nuevo = m.expand(reemplazo)
            if completo[inicio:fin] == nuevo:
                continue
            hubo_cambio = True
            primero_aplicado = False
            for t_el, s_ini, s_fin in spans:
                if s_fin <= inicio or s_ini >= fin:
                    continue
                txt = t_el.text or ""
                rel_ini = max(0, inicio - s_ini)
                rel_fin = min(len(txt), fin - s_ini)
                if not primero_aplicado:
                    _set_wt_text(t_el, txt[:rel_ini] + nuevo + txt[rel_fin:])
                    primero_aplicado = True
                else:
                    _set_wt_text(t_el, txt[:rel_ini] + txt[rel_fin:])

    return hubo_cambio


def _set_texto_en_omath_contenedor(contenedor, texto: str, solo_primer_run: bool = False) -> None:
    """Actualiza el texto de los runs <m:r>/<m:t> dentro de <m:num> o <m:den>."""
    runs = contenedor.findall(f"{{{M_NS}}}r")
    if not runs:
        return
    t_primero = runs[0].find(f"{{{M_NS}}}t")
    if t_primero is not None:
        t_primero.text = texto
        if texto != texto.strip():
            t_primero.set(XML_SPACE, "preserve")
    if not solo_primer_run:
        for r_extra in runs[1:]:
            contenedor.remove(r_extra)


def _actualizar_resultado_omath(omath_el, texto: str) -> None:
    """Reemplaza el valor situado tras el último '=' dentro de <m:oMath>."""
    tag_r = f"{{{M_NS}}}r"
    tag_t = f"{{{M_NS}}}t"
    hijos = list(omath_el)
    idx_igual = None
    for i, el in enumerate(hijos):
        if el.tag == tag_r:
            t_el = el.find(tag_t)
            if t_el is not None and "=" in (t_el.text or ""):
                idx_igual = i
    if idx_igual is None:
        return

    runs_posteriores = [el for el in hijos[idx_igual + 1 :] if el.tag == tag_r]
    if not runs_posteriores:
        return
    t_primero = runs_posteriores[0].find(tag_t)
    if t_primero is not None:
        t_primero.text = texto
    for r_extra in runs_posteriores[1:]:
        omath_el.remove(r_extra)


def actualizar_graficos_docx(ruta_docx: Path, ruta_excel: Path, datos: dict) -> None:
    """Actualiza los 7 gráficos nativos (títulos y cachés numéricas) y sus .rels."""
    indicativo = datos["indicativo"]
    nombre_estacion = datos["nombre_estacion"]
    anio_ref = datos["anio_ref"]
    etiqueta_est = f"{indicativo} {nombre_estacion}".strip()
    uri_excel = ruta_excel.resolve().as_uri()

    config_graficos = [
        (1, f"Precipitación mensual año {anio_ref}", datos["p_mes"]),
        (2, "Precipitación máxima mensual histórica (mm)", datos["prec_max_men"]),
        (3, f"Número de días de lluvia ≥ 0,1 mm (Año {anio_ref})", datos["dias_lluvia"]),
        (4, "Temperatura mínima absoluta mensual", datos["t_min_abs"]),
        (5, "Temperatura máxima absoluta mensual", datos["t_max_abs"]),
        (6, "Temperatura media mínima mensual", datos["t_med_min"]),
        (7, "Temperatura media máxima mensual", datos["t_med_max"]),
    ]
    mapa_charts = {f"word/charts/chart{idx}.xml": (titulo, serie) for idx, titulo, serie in config_graficos}
    mapa_rels = {f"word/charts/_rels/chart{idx}.xml.rels" for idx, _, _ in config_graficos}

    ruta_tmp = ruta_docx.with_suffix(".docx.tmp")
    with zipfile.ZipFile(ruta_docx, "r") as zin, zipfile.ZipFile(
        ruta_tmp, "w", compression=zipfile.ZIP_DEFLATED
    ) as zout:
        for item in zin.infolist():
            contenido = zin.read(item.filename)

            if item.filename in mapa_charts:
                titulo_l1, serie = mapa_charts[item.filename]
                root = etree.fromstring(contenido)

                # Actualizar caché del título del gráfico (primer <c:title> con <c:strCache>)
                for title_el in root.findall(f".//{{{C_NS}}}title"):
                    v_titulo = title_el.find(
                        f".//{{{C_NS}}}strRef/{{{C_NS}}}strCache/{{{C_NS}}}pt/{{{C_NS}}}v"
                    )
                    if v_titulo is not None:
                        v_titulo.text = f"{titulo_l1}\n{etiqueta_est}"
                        break

                # Actualizar los 12 valores de la serie en <c:val>...<c:numCache>
                num_cache = root.find(
                    f".//{{{C_NS}}}ser/{{{C_NS}}}val/{{{C_NS}}}numRef/{{{C_NS}}}numCache"
                )
                if num_cache is not None:
                    # Eliminar puntos existentes y reconstruir conservando <c:formatCode>
                    for pt in list(num_cache.findall(f"{{{C_NS}}}pt")):
                        num_cache.remove(pt)
                    pt_count = num_cache.find(f"{{{C_NS}}}ptCount")
                    if pt_count is None:
                        pt_count = etree.SubElement(num_cache, f"{{{C_NS}}}ptCount")
                    puntos_validos = [(i, v) for i, v in enumerate(serie[:12]) if v is not None]
                    pt_count.set("val", str(len(puntos_validos)))
                    for i, v in puntos_validos:
                        pt_el = etree.SubElement(num_cache, f"{{{C_NS}}}pt", idx=str(i))
                        v_el = etree.SubElement(pt_el, f"{{{C_NS}}}v")
                        v_el.text = fmt_xml_num(v)

                contenido = etree.tostring(
                    root, xml_declaration=True, encoding="UTF-8", standalone=True
                )

            elif item.filename in mapa_rels:
                root = etree.fromstring(contenido)
                for rel in root.findall(f"{{{REL_NS}}}Relationship"):
                    target = rel.get("Target", "")
                    if target.startswith("file:///") or target.lower().endswith(".xlsx"):
                        rel.set("Target", uri_excel)
                contenido = etree.tostring(
                    root, xml_declaration=True, encoding="UTF-8", standalone=True
                )

            zout.writestr(item, contenido)

    ruta_tmp.replace(ruta_docx)


def rellenar_word(
    ruta_plantilla_word: Path,
    ruta_excel: Path,
    datos: dict,
    ruta_salida_word: Path | None = None,
) -> Path:
    """Rellena la plantilla Word Climatologia_Tablas.docx preservando estilos, SEQ, OMML y gráficos."""
    doc = Document(str(ruta_plantilla_word))

    indicativo = datos["indicativo"]
    nombre_estacion = datos["nombre_estacion"]
    anio_ref = datos["anio_ref"]
    total_p = datos["total_p"]
    media_p = datos["media_p"]
    t_media = datos["t_media"]
    i_martonne = datos["i_martonne"]
    i_dantin = datos["i_dantin"]

    # --- 1. ACTUALIZAR LAS 8 TABLAS ---
    tablas = doc.tables

    # Tabla 1 (índice 0): Estación meteorológica de referencia
    t1 = tablas[0]
    set_cell_text(t1.rows[2].cells[0], indicativo)
    set_cell_text(t1.rows[2].cells[1], nombre_estacion)
    if datos["latitud"] is not None:
        set_cell_text(t1.rows[2].cells[2], datos["latitud"])
    if datos["longitud"] is not None:
        set_cell_text(t1.rows[2].cells[3], datos["longitud"])
    if datos["altitud"] is not None:
        set_cell_text(t1.rows[2].cells[4], str(datos["altitud"]))
    if datos["municipio"] is not None:
        set_cell_text(t1.rows[2].cells[5], datos["municipio"])

    # Tabla 2 (índice 1): Precipitación mensual
    t2 = tablas[1]
    set_cell_text(t2.rows[0].cells[0], f"TABLA 2 · PRECIPITACIÓN MENSUAL AÑO {anio_ref} (mm)")
    set_cell_text(t2.rows[0].cells[13], f"TOTAL ANUAL {anio_ref}")
    set_cell_text(t2.rows[2].cells[0], indicativo)
    for i, val in enumerate(datos["p_mes"][:12]):
        set_cell_text(t2.rows[2].cells[1 + i], fmt_es(val, 2))
    set_cell_text(t2.rows[2].cells[13], fmt_es(total_p, 2))
    set_cell_text(t2.rows[2].cells[14], fmt_es(media_p, 2))

    # Tabla 3 (índice 2): Precipitación máxima mensual histórica
    t3 = tablas[2]
    set_cell_text(t3.rows[2].cells[0], indicativo)
    for i, val in enumerate(datos["prec_max_men"][:12]):
        set_cell_text(t3.rows[2].cells[1 + i], fmt_es(val, 1))
    set_cell_text(t3.rows[2].cells[13], fmt_es(datos["max_prec_hist"], 1))
    for i, anio in enumerate(datos["anio_prec_max"][:12]):
        set_cell_text(t3.rows[3].cells[1 + i], fmt_anio(anio))

    # Tabla 4 (índice 3): Número de días de lluvia >= 0,1 mm
    t4 = tablas[3]
    set_cell_text(t4.rows[0].cells[0], f"TABLA 4 · NÚMERO DE DÍAS DE LLUVIA ≥ 0,1 mm (AÑO {anio_ref})")
    set_cell_text(t4.rows[2].cells[0], indicativo)
    for i, val in enumerate(datos["dias_lluvia"][:12]):
        set_cell_text(t4.rows[2].cells[1 + i], fmt_es(val, 0))
    set_cell_text(t4.rows[2].cells[13], fmt_es(datos["total_dias"], 0))
    set_cell_text(t4.rows[2].cells[14], fmt_es(datos["media_dias"], 1))

    # Tabla 5 (índice 4): Temperatura mínima absoluta mensual
    t5 = tablas[4]
    set_cell_text(t5.rows[2].cells[0], indicativo)
    for i, val in enumerate(datos["t_min_abs"][:12]):
        set_cell_text(t5.rows[2].cells[1 + i], fmt_es(val, 1))
    set_cell_text(t5.rows[2].cells[13], fmt_es(datos["min_t_abs"], 1))
    for i, anio in enumerate(datos["anio_t_min"][:12]):
        set_cell_text(t5.rows[3].cells[1 + i], fmt_anio(anio))

    # Tabla 6 (índice 5): Temperatura máxima absoluta mensual
    t6 = tablas[5]
    set_cell_text(t6.rows[2].cells[0], indicativo)
    for i, val in enumerate(datos["t_max_abs"][:12]):
        set_cell_text(t6.rows[2].cells[1 + i], fmt_es(val, 1))
    set_cell_text(t6.rows[2].cells[13], fmt_es(datos["max_t_abs"], 1))
    for i, anio in enumerate(datos["anio_t_max"][:12]):
        set_cell_text(t6.rows[3].cells[1 + i], fmt_anio(anio))

    # Tabla 7 (índice 6): Temperatura media mínima mensual
    t7 = tablas[6]
    set_cell_text(t7.rows[2].cells[0], indicativo)
    for i, val in enumerate(datos["t_med_min"][:12]):
        set_cell_text(t7.rows[2].cells[1 + i], fmt_es(val, 1))
    set_cell_text(t7.rows[2].cells[13], fmt_es(datos["media_t_med_min"], 1))
    set_cell_text(t7.rows[2].cells[14], fmt_es(datos["min_t_med_min"], 1))
    for i, anio in enumerate(datos["anio_t_med_min"][:12]):
        set_cell_text(t7.rows[3].cells[1 + i], fmt_anio(anio))

    # Tabla 8 (índice 7): Temperatura media máxima mensual
    t8 = tablas[7]
    set_cell_text(t8.rows[2].cells[0], indicativo)
    for i, val in enumerate(datos["t_med_max"][:12]):
        set_cell_text(t8.rows[2].cells[1 + i], fmt_es(val, 1))
    set_cell_text(t8.rows[2].cells[13], fmt_es(datos["media_t_med_max"], 1))
    set_cell_text(t8.rows[2].cells[14], fmt_es(datos["max_t_med_max"], 1))
    for i, anio in enumerate(datos["anio_t_med_max"][:12]):
        set_cell_text(t8.rows[3].cells[1 + i], fmt_anio(anio))

    # --- 2. ACTUALIZAR TEXTOS DINÁMICOS Y AÑOS (PRESERVANDO SEQ Y oMath) ---
    clase_martonne, rango_martonne = clasificar_martonne(i_martonne)
    clase_dantin, rango_dantin = clasificar_dantin(i_dantin)
    patron_anio = re.compile(r"\(Año\s+\d{4}\)", re.IGNORECASE)

    for p in doc.paragraphs:
        texto = p.text
        p_elem = p._p

        # Párrafo resumen de precipitación
        if "precipitación total anual registrada" in texto.lower():
            reemplazar_en_runs_directos(p_elem, r"(el año\s+)\d{4}", rf"\g<1>{anio_ref}")
            reemplazar_en_runs_directos(p_elem, r"(estación de referencia\s*\()[^)]+(\))", rf"\g<1>{indicativo}\g<2>")
            reemplazar_en_runs_directos(p_elem, r"(es de\s+)[\d.,]+(\s*mm)", rf"\g<1>{fmt_es(total_p, 2)}\g<2>")
            reemplazar_en_runs_directos(p_elem, r"(media mensual de\s+)[\d.,]+(\s*mm)", rf"\g<1>{fmt_es(media_p, 2)}\g<2>")

        # Títulos y pies con (Año YYYY) (Tabla 2, Figura 1, apartado días lluvia, Tabla 4, Figura 3)
        if patron_anio.search(texto):
            reemplazar_en_runs_directos(p_elem, patron_anio, f"(Año {anio_ref})")

        # Párrafo introductorio del Índice de Aridez de Martonne (mantiene intacto <m:oMath> de ºC))
        if "Índice de Aridez de Martonne" in texto:
            reemplazar_en_runs_directos(p_elem, r"(precipitación anual de\s+)\d{4}", rf"\g<1>{anio_ref}")
            reemplazar_en_runs_directos(p_elem, r"P\s*=\s*[\d.,]+\s*mm", f"P = {fmt_es(total_p, 2)} mm")
            reemplazar_en_runs_directos(p_elem, r"T\s*=\s*[\d.,]+", f"T = {fmt_es(t_media, 2)}")

        # Título previo a la ecuación de Dantín-Revenga (corrige tilde)
        if "Índice Termopluviométrico" in texto and (
            "Dantin-Revenga" in texto or "Datin-Revenga" in texto
        ):
            reemplazar_en_runs_directos(p_elem, r"Da[tn]t?[íi]n-Revenga", "Dantín-Revenga")

        # Párrafo de interpretación de Martonne y Dantín-Revenga
        if "sitúa el ámbito en el dominio" in texto and (
            "Datin-Revenga" in texto or "Dantín-Revenga" in texto or "Dantin-Revenga" in texto
        ):
            reemplazar_en_runs_directos(p_elem, r"Da[tn]t?[íi]n-Revenga", "Dantín-Revenga")
            reemplazar_en_runs_directos(
                p_elem,
                r"(sitúa el ámbito en el dominio\s+)[^(]+(\([^)]*\))",
                rf"\g<1>{clase_martonne} ({rango_martonne})",
            )
            reemplazar_en_runs_directos(
                p_elem,
                r"(lo califica como\s+)[^(]+(\([^)]*\))",
                rf"\g<1>{clase_dantin} ({rango_dantin})",
            )

        # --- 3. ACTUALIZAR ECUACIONES NATIVAS OMML (<m:oMath>) ---
        omaths = p_elem.findall(f".//{{{M_NS}}}oMath")
        for omath in omaths:
            fracciones = omath.findall(f"{{{M_NS}}}f")
            if len(fracciones) < 2:
                continue
            texto_ecuacion = "".join(t.text or "" for t in omath.findall(f".//{{{M_NS}}}t"))
            f2 = fracciones[1]
            num2 = f2.find(f"{{{M_NS}}}num")
            den2 = f2.find(f"{{{M_NS}}}den")

            if "100*T" in texto_ecuacion.replace(" ", ""):
                # Ecuación de Dantín-Revenga
                if num2 is not None:
                    _set_texto_en_omath_contenedor(num2, fmt_es(100.0 * t_media, 2))
                if den2 is not None:
                    _set_texto_en_omath_contenedor(den2, fmt_es(total_p, 2))
                _actualizar_resultado_omath(omath, fmt_es(i_dantin, 2))
            elif "+10" in texto_ecuacion.replace(" ", ""):
                # Ecuación de Martonne
                if num2 is not None:
                    _set_texto_en_omath_contenedor(num2, fmt_es(total_p, 2))
                if den2 is not None:
                    _set_texto_en_omath_contenedor(den2, fmt_es(t_media, 2), solo_primer_run=True)
                _actualizar_resultado_omath(omath, fmt_es(i_martonne, 2))

    # --- 4. GUARDAR WORD Y ACTUALIZAR LOS 7 GRÁFICOS VINCULADOS ---
    if ruta_salida_word is None:
        carpeta_salida = ruta_excel.parent
        carpeta_salida.mkdir(parents=True, exist_ok=True)
        sufijo_anio = f"_{anio_ref}" if anio_ref else ""
        ruta_salida_word = carpeta_salida / f"Climatologia_Tablas_{indicativo or 'AEMET'}{sufijo_anio}.docx"
    else:
        ruta_salida_word.parent.mkdir(parents=True, exist_ok=True)

    doc.save(str(ruta_salida_word))
    actualizar_graficos_docx(ruta_salida_word, ruta_excel, datos)

    print(f"OK -> Word generado en : {ruta_salida_word}")
    print(f"  Clasificación Martonne       : {clase_martonne} ({rango_martonne}) -> I = {fmt_es(i_martonne, 2)}")
    print(f"  Clasificación Dantín-Revenga : {clase_dantin} ({rango_dantin}) -> I_DR = {fmt_es(i_dantin, 2)}")
    print("=" * 60)
    return ruta_salida_word


def main():
    parser = argparse.ArgumentParser(
        description="Genera el Excel y el Word del Anejo 3 de Climatología desde los TXT JSON de AEMET."
    )
    parser.add_argument("--plantilla", type=Path, default=None, help="Ruta a Datos_Climatologicos_Anejo3.xlsx")
    parser.add_argument("--plantilla-word", type=Path, default=None, help="Ruta a Climatologia_Tablas.docx")
    parser.add_argument("--carpeta-datos", type=Path, default=None, help="Carpeta con los 3 TXT de AEMET")
    parser.add_argument("--mensuales", type=Path, default=None, help="Ruta a Mensuales.txt")
    parser.add_argument("--prec-ext", type=Path, default=None, help="Ruta a Precipitacion extremos.txt")
    parser.add_argument("--temp-ext", type=Path, default=None, help="Ruta a Temperatura extremos.txt")
    parser.add_argument("--salida", type=Path, default=None, help="Ruta del Excel de salida")
    parser.add_argument("--salida-word", type=Path, default=None, help="Ruta del Word de salida")
    parser.add_argument("--latitud", type=str, default=None, help="Ej: \"27° 55' 4'' N\"")
    parser.add_argument("--longitud", type=str, default=None, help="Ej: \"15° 23' 43'' O\"")
    parser.add_argument("--altitud", type=int, default=None, help="Altitud en metros (ej: 24)")
    parser.add_argument("--municipio", type=str, default=None, help="Ej: \"Ingenio (Gran Canaria)\"")
    args = parser.parse_args()

    carpetas_plantilla = [
        ROOT_DIR / "plantillas",
        BASE_DIR / "plantillas",
        ROOT_DIR,
        BASE_DIR,
        Path.cwd(),
    ]
    carpetas_datos = []
    if args.carpeta_datos:
        carpetas_datos.append(args.carpeta_datos)
    carpetas_datos.extend([
        ROOT_DIR / "entrada" / "climatologia",
        ROOT_DIR / "entradas" / "climatologia",
        BASE_DIR / "entrada" / "climatologia",
        BASE_DIR / "entradas" / "climatologia",
        ROOT_DIR / "entrada",
        ROOT_DIR / "entradas",
        BASE_DIR / "entradas",
        ROOT_DIR,
        BASE_DIR,
        Path.cwd(),
    ])

    ruta_plantilla = args.plantilla or localizar_archivo("Datos_Climatologicos_Anejo3.xlsx", carpetas_plantilla)
    ruta_plantilla_word = args.plantilla_word or localizar_archivo("Climatologia_Tablas.docx", carpetas_plantilla)
    ruta_mensuales = args.mensuales or localizar_archivo("Mensuales.txt", carpetas_datos)
    ruta_prec_ext = args.prec_ext or localizar_archivo("Precipitacion extremos.txt", carpetas_datos)
    ruta_temp_ext = args.temp_ext or localizar_archivo("Temperatura extremos.txt", carpetas_datos)

    ruta_excel, datos = rellenar_excel(
        ruta_plantilla=ruta_plantilla,
        ruta_mensuales=ruta_mensuales,
        ruta_prec_ext=ruta_prec_ext,
        ruta_temp_ext=ruta_temp_ext,
        ruta_salida=args.salida,
        latitud=args.latitud,
        longitud=args.longitud,
        altitud=args.altitud,
        municipio=args.municipio,
    )

    rellenar_word(
        ruta_plantilla_word=ruta_plantilla_word,
        ruta_excel=ruta_excel,
        datos=datos,
        ruta_salida_word=args.salida_word,
    )


if __name__ == "__main__":
    main()
