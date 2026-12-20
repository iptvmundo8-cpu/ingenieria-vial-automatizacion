#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Adaptador automático del PPTP maestro a partir de un presupuesto BC3 (FIEBDC-3).

Lee:
  - Plantilla Word: plantillas/Documento Nº3. PPTP_ESTANDAR.docx
  - Presupuesto BC3: pasado por --bc3 o el primer *.bc3 encontrado en entrada/

Genera en salidas/Documento Nº3 PPTP/:
  - PPTP_obra.docx (conservando estilos, fuentes, tablas y redacción literal)
  - pptp_pendientes.txt (artículos conservados, eliminados y partidas BC3 sin equivalencia)
"""

from __future__ import annotations

import argparse
import os
import re
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Set, Tuple

from docx import Document
from docx.oxml.ns import qn


PLANTILLA_DEFECTO = Path("plantillas") / "Documento Nº3. PPTP_ESTANDAR.docx"
CARPETA_ENTRADA_DEFECTO = Path("entrada")
CARPETA_SALIDAS_DEFECTO = Path("salidas") / "Documento Nº3 PPTP"

ARTICULOS_FIJOS_PARTE_1 = {100, 101, 102, 103, 104, 106, 107, 108, 109, 110, 111, 112}
ARTICULOS_FIJOS_EXTRA = {299}
ARTICULOS_FIJOS_PARTE_10 = {822, 823}
ARTICULOS_SIEMPRE_CONSERVADOS = (
    ARTICULOS_FIJOS_PARTE_1 | ARTICULOS_FIJOS_EXTRA | ARTICULOS_FIJOS_PARTE_10
)

# Mapa validado: número de artículo -> palabras clave normalizadas (sin tildes, minúsculas)
MAPA_ARTICULO_PALABRAS: Dict[int, Tuple[str, ...]] = {
    # Parte 2ª. Materiales básicos
    202: ("cemento", "cem i", "cem ii", "cem iv", "portland"),
    211: ("betun asfaltico", "betun 50/70", "betun 35/50", "ligante bituminoso"),
    212: ("betun modificado", "pmb", "bm3", "polimero"),
    214: ("emulsion bituminosa", "c60b", "c65b", "ecl", "ear"),
    240: ("acero corrugado", "b500s", "b500sd", "b400s", "barra corrugada", "ferralla"),
    241: ("malla electrosoldada", "mallazo", "me 15", "me 20"),
    255: ("acero inoxidable", "aisi 304", "aisi 316", "inox"),
    262: ("electrodo", "soldadura", "soldado"),
    263: ("galvanizado", "cincado", "acero galvanizado"),
    272: ("pintura epoxi", "imprimacion anticorrosiva", "resina epoxi"),
    274: ("pintura aluminio", "pintura metalica"),
    277: ("termoplastico", "pintura vial", "marca vial"),
    278: ("microesfera", "arido antideslizante"),
    280: ("agua de amasado", "hormigon", "mortero"),
    281: ("aditivo", "plastificante", "superplastificante", "aireante"),
    283: ("adicion", "ceniza volante", "humo de silice"),
    285: ("filmogeno", "liquido de curado", "curado de hormigon"),
    286: ("madera", "tablon", "encofrado de madera", "traviesa"),
    287: ("escollera", "mamposteria", "piedra natural", "muro de piedra"),
    288: ("baldosa", "pavimento tactil", "podotactil", "adoquin"),
    290: ("geotextil", "lamina geotextil", "fieltro no tejido"),
    291: ("arena de rio", "arena lavada", "arido fino", "mortero"),
    292: ("arido", "grava", "gravilla", "machaqueo"),
    293: (
        "tuberia",
        "tubo",
        "conduccion",
        "fundicion ductil",
        "pead",
        "pvc",
        "prfv",
        "colector",
        "prueba de presion",
        "prueba hidraulica",
    ),
    294: ("codo", "te ", "reduccion", "manguito", "brida", "carrete", "pieza especial", "collarin"),
    295: ("marco prefabricado", "tubo de hormigon", "obra de fabrica prefabricada"),
    296: ("valvula", "ventosa", "desague", "compuerta", "llave de paso", "calderin", "regulador"),
    297: ("tubo corrugado", "prisma de hormigon", "canalizacion electrica", "telecomunicaciones"),
    # Parte 3ª. Explanaciones
    300: ("desbroce", "limpieza de terreno", "limpieza superficial", "tala", "despeje"),
    301: ("demolicion", "derribo", "levantado", "picado", "retirada de"),
    302: ("escarificacion", "compactacion de explanada"),
    303: ("escarificacion de firme", "firme existente"),
    304: ("corte de pavimento", "corte con disco", "cortadora"),
    305: ("fresado", "fresadora"),
    320: ("desmonte", "excavacion a cielo abierto", "vaciado", "prestamo"),
    321: ("zanja", "pozo", "excavacion en zanja", "cimentacion", "zapata"),
    322: ("roca", "talud en roca", "martillo picador", "voladura"),
    323: ("camino de obra", "acceso provisional", "desvio de obra"),
    330: ("terraplen", "relleno en terraplen"),
    331: ("pedraplen",),
    332: (
        "relleno localizado",
        "relleno de zanja",
        "relleno compactado",
        "cama de arena",
        "envolvente",
        "trasdos",
        "compactacion de zanja",
    ),
    333: ("todo-uno", "todo uno", "relleno todo uno"),
    335: ("auscultacion", "inclinometro", "piezometro", "hito de control"),
    340: ("refino de explanada", "terminacion de explanada", "nivelacion"),
    341: ("refino de talud", "perfilado de talud"),
    343: ("berma",),
    # Parte 4ª. Drenaje y conducciones
    400: ("cuneta",),
    410: ("arqueta", "pozo de registro", "camara de valvulas", "pozo de resalto"),
    411: ("imbornal", "sumidero", "rejilla"),
    412: ("colector de pe", "colector pead", "saneamiento pe", "corrugado pe"),
    413: ("tubo de hormigon armado", "marco de hormigon", "obra de drenaje transversal", "odt"),
    421: ("material drenante", "grava drenante", "relleno drenante"),
    422: ("geotextil", "filtro geotextil", "separacion"),
    423: ("dren subterraneo", "tubo dren", "tubo poroso", "drenaje profundo"),
    # Parte 5ª. Firmes
    510: ("zahorra", "za-20", "za-25", "subbase", "base granular"),
    530: ("imprimacion", "riego de imprimacion"),
    531: ("adherencia", "riego de adherencia"),
    542: (
        "mezcla bituminosa",
        "aglomerado",
        "ac16",
        "ac22",
        "ac32",
        "hormigon bituminoso",
        "asfalto",
        "reposicion de firme",
    ),
    555: ("acera", "pavimento peatonal", "baldosa", "adoquin", "pavimento impreso"),
    570: ("bordillo", "rigola", "caz"),
    # Parte 6ª. Estructuras y obras de fábrica
    600: ("armadura", "acero b500", "ferralla", "mallazo"),
    610: ("hormigon", "ha-25", "ha-30", "hm-20", "hl-15", "hormigon de limpieza"),
    611: ("mortero", "enfoscado", "mortero de cemento"),
    630: ("zapata", "muro de hormigon", "losa", "solera", "dado de hormigon", "anclaje de hormigon"),
    680: ("encofrado", "desencofrado", "molde"),
    690: ("impermeabilizacion", "lamina asfaltica", "pintura bituminosa", "drenaje de trasdos"),
    693: ("prefabricado", "montaje de prefabricado", "tapa prefabricada"),
    # Parte 7ª. Señalización e instalaciones
    700: ("marca vial", "pintura reflexiva", "paso de peatones", "linea continua", "simbolo vial"),
    701: ("senal vertical", "cartel", "hito", "poste de senal", "balizamiento"),
    740: (
        "alumbrado",
        "farola",
        "luminaria",
        "cuadro electrico",
        "cable",
        "puesta a tierra",
        "baja tension",
        "media tension",
    ),
    # Parte 8ª. Reposición de servicios
    750: (
        "reposicion de agua",
        "reposicion de abastecimiento",
        "acometida de agua",
        "servicio afectado agua",
    ),
    752: (
        "reposicion electrica",
        "linea electrica",
        "centro de transformacion",
        "apoyo electrico",
        "servicio afectado electrico",
    ),
    # Parte 9ª. Varios y equipamiento urbano
    753: ("hidrante", "boca de incendio"),
    760: ("riego", "goteo", "electrovalvula", "aspersor", "programador de riego"),
    770: ("plantacion", "hidrosiembra", "jardineria", "tierra vegetal", "arbol", "arbusto"),
    780: ("juego infantil", "parque infantil", "pavimento de seguridad", "caucho"),
    790: ("contenedor", "isla ecologica", "residuos urbanos"),
}

# Palabras clave cubiertas por artículos fijos (Parte 1ª y Parte 10ª) para no marcarlas como "sin equivalencia"
PALABRAS_CUBIERTAS_POR_FIJOS: Dict[int, Tuple[str, ...]] = {
    103: ("replanteo",),
    104: ("ensayo", "control de calidad"),
    108: ("seguridad y salud", "seguridad, salud"),
    111: ("gestion de residuos", "rcd"),
    822: ("limpieza final", "remates finales"),
    823: ("gestion de rcd", "residuos de construccion"),
}

# Reglas de dependencias automáticas entre artículos
DEPENDENCIAS_ARTICULOS: Dict[int, Tuple[int, ...]] = {
    293: (321, 332, 294),
    412: (321, 332, 293, 294),
    413: (321, 332, 295),
    750: (321, 332, 293, 294, 296),
    610: (202, 280, 281, 292, 611, 680),
    630: (202, 280, 281, 292, 610, 611, 680),
    410: (202, 280, 281, 292, 610, 611, 680),
    411: (202, 280, 281, 292, 610, 611, 680),
    600: (240, 241, 610),
    240: (600, 610),
    241: (600, 610),
    542: (211, 212, 214, 292, 304, 510, 530, 531),
    555: (288, 291, 610, 611),
    570: (288, 291, 610, 611),
    423: (290, 421, 422, 321),
    700: (277, 278),
    701: (263, 272, 610, 630),
    740: (297, 321, 332),
    752: (297, 321, 332),
}


@dataclass
class PartidaBC3:
    codigo: str
    unidad: str
    resumen: str
    texto_largo: str = ""

    @property
    def texto_completo(self) -> str:
        return f"{self.resumen} {self.texto_largo}".strip()


def normalizar_texto(texto: str) -> str:
    """Convierte a minúsculas sin tildes ni signos extra para búsqueda robusta."""
    s = unicodedata.normalize("NFKD", texto.lower())
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = re.sub(r"\s+", " ", s)
    return s.strip()


def leer_bc3(ruta_bc3: Path) -> Tuple[str, List[PartidaBC3], List[str]]:
    """Lee un archivo FIEBDC-3 (.bc3) con fallback de codificación cp1252/latin-1/utf-8."""
    raw = ruta_bc3.read_bytes()
    texto = None
    for enc in ("cp1252", "latin-1", "utf-8"):
        try:
            texto = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if texto is None:
        texto = raw.decode("latin-1", errors="replace")

    # Reunir registros que empiezan por ~
    registros: List[str] = []
    for linea in texto.splitlines():
        if linea.startswith("~"):
            registros.append(linea)
        elif registros:
            registros[-1] += " " + linea.strip()

    nombre_obra = ""
    capitulos: List[str] = []
    conceptos: Dict[str, PartidaBC3] = {}
    textos_largos: Dict[str, str] = {}

    for reg in registros:
        partes = reg.split("|")
        tipo = partes[0].strip().upper()
        if tipo == "~C" and len(partes) >= 4:
            codigo = partes[1].strip()
            unidad = partes[2].strip()
            resumen = partes[3].strip()
            if codigo.endswith("##") and not nombre_obra:
                nombre_obra = resumen
            elif "#" in codigo:
                if resumen:
                    capitulos.append(resumen)
            else:
                conceptos[codigo] = PartidaBC3(codigo=codigo, unidad=unidad, resumen=resumen)
        elif tipo == "~T" and len(partes) >= 3:
            codigo = partes[1].strip()
            txt = partes[2].strip()
            if codigo and txt:
                textos_largos[codigo] = txt

    for cod, p in conceptos.items():
        if cod in textos_largos:
            p.texto_largo = textos_largos[cod]

    return nombre_obra, list(conceptos.values()), capitulos


def clasificar_partidas_bc3(
    partidas: Sequence[PartidaBC3],
    articulos_disponibles: Set[int],
) -> Tuple[Set[int], Set[int], Dict[str, List[int]], List[PartidaBC3]]:
    """Mapea partidas BC3 a artículos del PPTP y resuelve dependencias."""
    articulos_directos: Set[int] = set()
    mapa_partida_arts: Dict[str, List[int]] = {}
    sin_equivalencia: List[PartidaBC3] = []

    for p in partidas:
        txt_norm = normalizar_texto(p.texto_completo)
        encontrados: List[int] = []
        for art, kws in MAPA_ARTICULO_PALABRAS.items():
            if art not in articulos_disponibles:
                continue
            if any(kw in txt_norm for kw in kws):
                encontrados.append(art)
                articulos_directos.add(art)

        # Comprobar si aplica también a artículos fijos (Parte 1ª / 10ª)
        cubierta_por_fijo = False
        for art_fijo, kws in PALABRAS_CUBIERTAS_POR_FIJOS.items():
            if any(kw in txt_norm for kw in kws):
                encontrados.append(art_fijo)
                cubierta_por_fijo = True

        if encontrados:
            mapa_partida_arts[p.codigo] = sorted(set(encontrados))
        elif not cubierta_por_fijo:
            sin_equivalencia.append(p)

    # Resolver dependencias transitivamente
    articulos_con_deps = set(articulos_directos)
    cambiado = True
    while cambiado:
        cambiado = False
        for art in list(articulos_con_deps):
            for dep in DEPENDENCIAS_ARTICULOS.get(art, ()):
                if dep in articulos_disponibles and dep not in articulos_con_deps:
                    articulos_con_deps.add(dep)
                    cambiado = True

    articulos_finales = (articulos_con_deps | ARTICULOS_SIEMPRE_CONSERVADOS) & articulos_disponibles
    return articulos_directos, articulos_finales, mapa_partida_arts, sin_equivalencia


def reemplazar_marcador_en_parrafo(p, marcador: str, valor: str) -> bool:
    """Reemplaza un marcador en un párrafo conservando el formato de los runs."""
    texto_completo = p.text
    if marcador not in texto_completo:
        return False

    # Intento rápido: si está completo dentro de un único run
    reemplazado_en_run = False
    for r in p.runs:
        if marcador in r.text:
            r.text = r.text.replace(marcador, valor)
            reemplazado_en_run = True
    if reemplazado_en_run:
        return True

    # Si está partido entre varios runs, reconstruir spans
    while marcador in p.text:
        runs = p.runs
        pos = p.text.index(marcador)
        fin = pos + len(marcador)
        acum = 0
        for r in runs:
            r_ini = acum
            r_fin = acum + len(r.text)
            acum = r_fin
            if r_fin <= pos or r_ini >= fin:
                continue
            loc_ini = max(0, pos - r_ini)
            loc_fin = min(len(r.text), fin - r_ini)
            if r_ini <= pos < r_fin:
                r.text = r.text[:loc_ini] + valor + r.text[loc_fin:]
            else:
                r.text = r.text[:loc_ini] + r.text[loc_fin:]
    return True


def reemplazar_marcadores_documento(
    doc: Document,
    titulo: str,
    municipio: str,
    isla: str,
    descripcion: str,
) -> None:
    """Reemplaza los 4 marcadores en párrafos, tablas y encabezados/pies."""
    reemplazos = {
        "[TÍTULO DEL PROYECTO]": titulo,
        "[MUNICIPIO]": municipio,
        "[ISLA]": isla,
        "[DESCRIPCIÓN RESUMIDA DE LAS OBRAS OBJETO DEL PROYECTO]": descripcion,
    }

    def procesar_parrafos(parrafos):
        for p in parrafos:
            if "[" not in p.text:
                continue
            for m, v in reemplazos.items():
                reemplazar_marcador_en_parrafo(p, m, v)

    procesar_parrafos(doc.paragraphs)
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                procesar_parrafos(cell.paragraphs)
    for sec in doc.sections:
        for hf in (sec.header, sec.footer, sec.first_page_header, sec.first_page_footer):
            procesar_parrafos(hf.paragraphs)


def podar_articulos_documento(
    doc: Document,
    articulos_conservados: Set[int],
) -> Tuple[List[Tuple[int, str]], List[Tuple[int, str]]]:
    """Elimina del cuerpo y de la tabla de contenidos los artículos no aplicables,
    conservando intactos el formato, tablas y redacción de los artículos mantenidos."""
    body = doc.element.body
    hijos = list(body)

    re_parte = re.compile(r"^PARTE\s+(\d+)[ªºa]?\b")
    re_articulo = re.compile(r"^ART[IÍ]CULO\s+(\d+)\b")

    # Identificar bloques en el cuerpo (saltando entradas de índice TOC y viñetas)
    bloques: List[Tuple[str, Optional[int], str, int]] = []  # (tipo, num, titulo, idx_body)
    for idx, el in enumerate(hijos):
        if el.tag != qn("w:p"):
            continue
        # Comprobar estilo para saltar TOC y viñetas
        pPr = el.find(qn("w:pPr"))
        estilo_id = ""
        if pPr is not None:
            pStyle = pPr.find(qn("w:pStyle"))
            if pStyle is not None:
                estilo_id = pStyle.get(qn("w:val"), "")
        est_low = estilo_id.lower()
        if est_low.startswith("toc") or est_low.startswith("tdc") or est_low.startswith("vi"):
            continue

        texto = "".join(t.text or "" for t in el.iter(qn("w:t"))).strip()
        if not texto:
            continue

        m_art = re_articulo.match(texto)
        if m_art:
            bloques.append(("ART", int(m_art.group(1)), texto, idx))
            continue
        m_parte = re_parte.match(texto)
        if m_parte and len(texto) < 120:
            bloques.append(("PARTE", int(m_parte.group(1)), texto, idx))

    # Determinar rangos de cada bloque hasta el siguiente bloque (o sectPr final)
    n_hijos = len(hijos)
    fin_cuerpo = n_hijos - 1 if hijos and hijos[-1].tag == qn("w:sectPr") else n_hijos

    elementos_a_eliminar: Set[int] = set()
    conservados_info: List[Tuple[int, str]] = []
    eliminados_info: List[Tuple[int, str]] = []
    partes_con_contenido: Set[int] = set()

    parte_actual: Optional[int] = None
    bloques_parte: Dict[int, Tuple[int, int]] = {}

    for b_idx, (tipo, num, titulo, ini) in enumerate(bloques):
        fin = bloques[b_idx + 1][3] if b_idx + 1 < len(bloques) else fin_cuerpo
        if tipo == "PARTE" and num is not None:
            parte_actual = num
            bloques_parte[num] = (ini, fin)
        elif tipo == "ART" and num is not None:
            if num in articulos_conservados:
                conservados_info.append((num, titulo))
                if parte_actual is not None:
                    partes_con_contenido.add(parte_actual)
            else:
                eliminados_info.append((num, titulo))
                for k in range(ini, fin):
                    elementos_a_eliminar.add(k)

    # Si una PARTE completa (excepto 1 y 10) quedó sin ningún artículo conservado, eliminar su cabecera
    for num_p, (ini, fin) in bloques_parte.items():
        if num_p not in (1, 10) and num_p not in partes_con_contenido:
            for k in range(ini, fin):
                elementos_a_eliminar.add(k)

    # Limpiar también entradas TOC correspondientes a artículos eliminados
    arts_elim_nums = {num for num, _ in eliminados_info}
    for idx, el in enumerate(hijos):
        if el.tag != qn("w:p"):
            continue
        pPr = el.find(qn("w:pPr"))
        estilo_id = ""
        if pPr is not None:
            pStyle = pPr.find(qn("w:pStyle"))
            if pStyle is not None:
                estilo_id = pStyle.get(qn("w:val"), "")
        if not (estilo_id.lower().startswith("toc") or estilo_id.lower().startswith("tdc")):
            continue
        texto = "".join(t.text or "" for t in el.iter(qn("w:t"))).strip()
        m_a = re.search(r"ART[IÍ]CULO\s+(\d+)\b", texto, re.I)
        m_sub = re.match(r"^(\d{3})\.\d+", texto)
        if m_a and int(m_a.group(1)) in arts_elim_nums:
            elementos_a_eliminar.add(idx)
        elif m_sub and int(m_sub.group(1)) in arts_elim_nums:
            elementos_a_eliminar.add(idx)

    # Eliminar en orden inverso
    for idx in sorted(elementos_a_eliminar, reverse=True):
        el = hijos[idx]
        if el.getparent() is not None:
            el.getparent().remove(el)

    return conservados_info, eliminados_info


def obtener_articulos_disponibles(doc: Document) -> Dict[int, str]:
    """Devuelve {numero_articulo: titulo_completo} presentes en el cuerpo del PPTP."""
    re_art = re.compile(r"^ART[IÍ]CULO\s+(\d+)\b")
    disponibles: Dict[int, str] = {}
    for p in doc.paragraphs:
        st = p.style.name.lower()
        if st.startswith("toc") or st.startswith("vi"):
            continue
        txt = p.text.strip()
        m = re_art.match(txt)
        if m:
            num = int(m.group(1))
            if num not in disponibles:
                disponibles[num] = txt
    return disponibles


def buscar_primer_bc3(carpeta_entrada: Path) -> Optional[Path]:
    """Busca el primer archivo .bc3 dentro de la carpeta de entrada."""
    if not carpeta_entrada.is_dir():
        return None
    candidatos = sorted(
        [p for p in carpeta_entrada.iterdir() if p.is_file() and p.suffix.lower() == ".bc3"]
    )
    return candidatos[0] if candidatos else None


def escribir_informe_pendientes(
    ruta_txt: Path,
    ruta_bc3: Path,
    titulo: str,
    partidas: Sequence[PartidaBC3],
    mapa_partida_arts: Dict[str, List[int]],
    sin_equivalencia: Sequence[PartidaBC3],
    articulos_directos: Set[int],
    conservados_info: Sequence[Tuple[int, str]],
    eliminados_info: Sequence[Tuple[int, str]],
) -> None:
    """Genera pptp_pendientes.txt con trazabilidad completa."""
    lineas: List[str] = [
        "========================================================================",
        "INFORME DE ADAPTACIÓN DEL PPTP (pptp_pendientes.txt)",
        "========================================================================",
        f"Presupuesto BC3 : {ruta_bc3}",
        f"Título proyecto : {titulo}",
        f"Partidas BC3    : {len(partidas)}",
        f"Art. conservados: {len(conservados_info)}",
        f"Art. eliminados : {len(eliminados_info)}",
        f"Sin equivalencia: {len(sin_equivalencia)}",
        "",
        "------------------------------------------------------------------------",
        "1. ARTÍCULOS CONSERVADOS",
        "------------------------------------------------------------------------",
    ]
    for num, tit in conservados_info:
        if num in ARTICULOS_SIEMPRE_CONSERVADOS:
            origen = "FIJO"
        elif num in articulos_directos:
            origen = "BC3"
        else:
            origen = "DEPENDENCIA"
        lineas.append(f"  [{origen:11s}] {tit}")

    lineas.extend([
        "",
        "------------------------------------------------------------------------",
        "2. ARTÍCULOS ELIMINADOS",
        "------------------------------------------------------------------------",
    ])
    for _, tit in eliminados_info:
        lineas.append(f"  [ELIMINADO  ] {tit}")

    lineas.extend([
        "",
        "------------------------------------------------------------------------",
        "3. PARTIDAS DEL BC3 SIN EQUIVALENCIA EN EL PPTP BASE",
        "------------------------------------------------------------------------",
    ])
    if not sin_equivalencia:
        lineas.append("  Ninguna. Todas las partidas del BC3 quedaron cubiertas.")
    else:
        for p in sin_equivalencia:
            lineas.append(f"  - [{p.codigo}] ({p.unidad}) {p.resumen}")

    lineas.extend([
        "",
        "------------------------------------------------------------------------",
        "4. TRAZABILIDAD PARTIDAS BC3 -> ARTÍCULOS",
        "------------------------------------------------------------------------",
    ])
    for p in partidas:
        arts = mapa_partida_arts.get(p.codigo)
        arts_str = ", ".join(str(a) for a in arts) if arts else "SIN EQUIVALENCIA"
        lineas.append(f"  - [{p.codigo}] {p.resumen}  -->  Artículos: {arts_str}")

    ruta_txt.write_text("\n".join(lineas) + "\n", encoding="utf-8")


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = argparse.ArgumentParser(
        description="Adapta el PPTP estándar a una obra a partir de un archivo BC3."
    )
    parser.add_argument(
        "--bc3",
        type=Path,
        default=None,
        help="Ruta al presupuesto .bc3 (por defecto, primer .bc3 en entrada/).",
    )
    parser.add_argument(
        "--plantilla",
        type=Path,
        default=PLANTILLA_DEFECTO,
        help="Ruta al PPTP maestro en Word.",
    )
    parser.add_argument(
        "--salidas",
        type=Path,
        default=CARPETA_SALIDAS_DEFECTO,
        help="Carpeta de salida (por defecto: salidas/Documento Nº3 PPTP/).",
    )
    parser.add_argument("--titulo", type=str, default=None, help="Título del proyecto.")
    parser.add_argument("--municipio", type=str, default="[MUNICIPIO]", help="Municipio de la obra.")
    parser.add_argument("--isla", type=str, default="[ISLA]", help="Isla de la obra.")
    parser.add_argument(
        "--descripcion",
        type=str,
        default=None,
        help="Descripción resumida de las obras objeto del proyecto.",
    )

    args = parser.parse_args(argv)

    ruta_bc3 = args.bc3 if args.bc3 is not None else buscar_primer_bc3(CARPETA_ENTRADA_DEFECTO)
    if ruta_bc3 is None:
        print(
            f"[AVISO] No se encontró ningún archivo .bc3 en '{CARPETA_ENTRADA_DEFECTO}'. "
            "No se generó ningún PPTP."
        )
        return 0
    if not ruta_bc3.is_file():
        print(f"[AVISO] No existe el archivo BC3 indicado: {ruta_bc3}")
        return 0

    if not args.plantilla.is_file():
        print(f"[ERROR] No se encontró la plantilla PPTP: {args.plantilla}")
        return 1

    nombre_obra, partidas, capitulos = leer_bc3(ruta_bc3)
    titulo = args.titulo or nombre_obra or ruta_bc3.stem
    descripcion = args.descripcion or (
        "; ".join(capitulos[:6]) if capitulos else "las actuaciones definidas en el presupuesto del proyecto"
    )

    doc = Document(str(args.plantilla))
    disponibles = obtener_articulos_disponibles(doc)
    articulos_directos, articulos_finales, mapa_partida_arts, sin_equivalencia = (
        clasificar_partidas_bc3(partidas, set(disponibles.keys()))
    )

    reemplazar_marcadores_documento(
        doc=doc,
        titulo=titulo,
        municipio=args.municipio,
        isla=args.isla,
        descripcion=descripcion,
    )
    conservados_info, eliminados_info = podar_articulos_documento(doc, articulos_finales)

    os.makedirs(args.salidas, exist_ok=True)
    ruta_docx = args.salidas / "PPTP_obra.docx"
    ruta_txt = args.salidas / "pptp_pendientes.txt"

    doc.save(str(ruta_docx))
    escribir_informe_pendientes(
        ruta_txt=ruta_txt,
        ruta_bc3=ruta_bc3,
        titulo=titulo,
        partidas=partidas,
        mapa_partida_arts=mapa_partida_arts,
        sin_equivalencia=sin_equivalencia,
        articulos_directos=articulos_directos,
        conservados_info=conservados_info,
        eliminados_info=eliminados_info,
    )

    print(f"[OK] PPTP generado: {ruta_docx}")
    print(f"[OK] Informe generado: {ruta_txt}")
    print(
        f"     Partidas BC3: {len(partidas)} | Art. conservados: {len(conservados_info)} | "
        f"Art. eliminados: {len(eliminados_info)} | Sin equivalencia: {len(sin_equivalencia)}"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
