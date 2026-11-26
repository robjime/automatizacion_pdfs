#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
actualizar_excel_arbitro.py
============================

Automatiza el paso de "copiar a mano" los datos de una Designacion de
Arbitro (PDF del comite de arbitros de tu federacion) a tu
Excel de partidos arbitrados.

USO
---
Un solo PDF:
    python actualizar_excel_arbitro.py --pdf "designacion.pdf" --excel "partidos_arbitrados.xlsx"

Una carpeta entera de PDFs (por ejemplo, donde guardas los adjuntos de Gmail):
    python actualizar_excel_arbitro.py --carpeta "C:/Designaciones" --excel "partidos_arbitrados.xlsx"

Por defecto crea una copia nueva "partidos_arbitrados_actualizado.xlsx" para
que puedas revisar el resultado antes de sobrescribir tu archivo original.
Si ya has comprobado que funciona bien, anade --in-place para que modifique
directamente el Excel original (haz backup antes la primera vez).

DEPENDENCIAS
------------
    pip install pdfplumber openpyxl

NOTA IMPORTANTE
---------------
Este script asume que tu Excel real tiene la misma estructura que me
mostraste: columnas A-H (Fecha, Tipo de Arbitro, Categoria, Partido,
Pago por Partido, Pago por desplazamiento, Total, Pagado), organizadas en
bloques "TEMPORADA XX/YY" -> nombre de MES en mayusculas -> filas de
partidos -> fila de subtotal. Si tu archivo real tiene alguna columna
distinta o esta en otra hoja, ajusta las constantes de la seccion
"CONFIGURACION" mas abajo.
"""

import argparse
import re
from decimal import ROUND_HALF_UP, Decimal
import shutil
from copy import copy
import sys
import unicodedata
from datetime import datetime
from pathlib import Path

import pdfplumber
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from utilidades import avisar, cargar_config, configurar_logging, logger

# ----------------------------------------------------------------------
# CONFIGURACION - ajusta esto si tu Excel real difiere del modelo
# ----------------------------------------------------------------------
HOJA = None  # None = usa la hoja activa. O pon el nombre exacto, ej: "Hoja1"
COL_FECHA = 1        # A
COL_TIPO = 2         # B
COL_CATEGORIA = 3    # C
COL_PARTIDO = 4      # D
COL_PAGO_PARTIDO = 5 # E
COL_DESPLAZ = 6      # F
COL_TOTAL = 7        # G
COL_PAGADO = 8       # H

MESES = ["ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO", "JULIO",
         "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE"]


# ----------------------------------------------------------------------
# 1. EXTRAER DATOS DEL PDF
# ----------------------------------------------------------------------
def _norm(txt: str) -> str:
    """Quita saltos de linea raros para que las regex funcionen bien."""
    return re.sub(r"\s+", " ", txt).strip()


# --- Configuracion personal: se lee de config.json (ver config.ejemplo.json) ---
# Asi el codigo es generico y tus categorias y nombres reales no se suben a git.
_CONFIG = cargar_config()
# "texto de la categoria en el PDF" -> "como la escribes tu en el Excel". Se compara sin
# tildes, mayusculas ni espacios de mas, y se aplica antes que la limpieza automatica.
CATEGORIAS_ALIAS = dict(_CONFIG.get("categorias_alias", {}))
# Familias de categorias sin ordinal: [patron sobre el texto sin tildes y en minusculas, resultado]
CATEGORIAS_PATRONES = [tuple(p) for p in _CONFIG.get("categorias_patrones", [])]
# Sustituciones de palabra sueltas tras la limpieza (p. ej. plural -> singular)
PALABRAS_ALIAS = dict(_CONFIG.get("palabras_alias", {}))


def _clave_cat(txt: str) -> str:
    return re.sub(r"\s+", " ", _strip_accents(txt)).strip(" ,.").lower()


def categoria_por_tabla(raw: str):
    """Devuelve el nombre de tu Excel si la categoria esta en CATEGORIAS_ALIAS o encaja en
    CATEGORIAS_PATRONES; si no, None."""
    k = _clave_cat(raw)
    for orig, nuevo in CATEGORIAS_ALIAS.items():
        if _clave_cat(orig) == k:
            return nuevo
    for patron, nuevo in CATEGORIAS_PATRONES:
        if re.search(patron, k):
            return nuevo
    return None


def limpiar_categoria(raw: str) -> str:
    """'2ª División Provincial de Juveniles' -> '2º Juveniles'.
    Solo simplifica las categorias que empiezan por ordinal; el resto se deja tal cual
    (p. ej. nombres de liga sin ordinal)."""
    raw = re.sub(r"\s+", " ", raw).strip(" ,.")
    alias = categoria_por_tabla(raw)
    if alias:
        return alias
    c = raw.replace("ª", "º")
    if re.match(r"^\d+º\s", c):
        c = re.sub(r"^(\d+º)\s+Divisi[oó]n\s+", r"\1 ", c, flags=re.I)
        c = re.sub(r"\bProvincial\b\s*", "", c, flags=re.I)  # tu hoja no lo incluye
        c = re.sub(r"\s+de\s+", " ", c, flags=re.I)
    c = re.sub(r"\s+", " ", c).strip()
    return " ".join(PALABRAS_ALIAS.get(w, w) for w in c.split(" "))


def _avisar_si_categoria_desconocida(categoria_raw: str, categoria_limpia: str, archivo: str):
    """Las categorias que empiezan por ordinal ('2ª Division...') se limpian con una
    heuristica de confianza. Las que no (nombres de liga sin ordinal) se copian tal cual
    sin saber si es justo como las escribes tu -- por eso avisamos, para que las revises o
    las anadas a "categorias_alias" de config.json si hace falta."""
    raw = re.sub(r"\s+", " ", categoria_raw).strip(" ,.")
    if categoria_por_tabla(raw) is not None or re.match(r"^\d+[ªa]\s", raw):
        return
    msg = (f"Categoría sin patrón reconocido en {archivo}: \"{raw}\" se ha guardado tal cual "
           f"como \"{categoria_limpia}\". Revisa esa fila; si quieres, añádela a CATEGORIAS_ALIAS.")
    logger.warning(msg)
    avisar(msg)


def separar_equipos_y_categoria(texto: str):
    """Devuelve (equipo1, equipo2, categoria_cruda).
    Toma todo lo que hay entre 'entre los equipos' y ', grupo' / ', jornada', separa la
    categoria en el ULTIMO ' de la ' y los equipos en la primera ' y ' que no sea parte de
    un nombre tipo 'C. y D. Equipo'."""
    m = re.search(
        r"entre\s+los\s+equipos\s+(.+?)(?:,\s*grupo\b|,\s*jornada\b|\s+El\s+partido\s+tendr[aá]\s+lugar)",
        texto, re.IGNORECASE)
    if not m:
        raise ValueError("no se pudo localizar el bloque de equipos/categoria")
    segmento = re.sub(r"\(\d+\)\s*", "", m.group(1))  # quita codigos numericos entre parentesis

    idx = segmento.lower().rfind(" de la ")
    if idx == -1:
        raise ValueError("no se pudo separar la categoria de los equipos")
    equipos_txt, categoria_raw = segmento[:idx], segmento[idx + len(" de la "):]

    candidatos = [
        sep for sep in re.finditer(r"\s+y\s+", equipos_txt)
        if not re.search(r"(?:^|\s)[A-ZÁÉÍÓÚ]\.$", equipos_txt[:sep.start()])
    ]
    if not candidatos:
        raise ValueError("no se pudo separar los dos equipos")
    if len(candidatos) > 1:
        logger.warning("Nombre de equipos ambiguo, revisa la fila: %s", equipos_txt)
    sep = candidatos[0]
    return equipos_txt[:sep.start()].strip(), equipos_txt[sep.end():].strip(), categoria_raw.strip()


def _separar_campo_municipio(bloque: str):
    """Separa 'campo de municipio'. Primero prueba cada ' de ' (sin distinguir mayusculas) y se
    queda con el corte tras el cual hay un municipio YA conocido por config.json: asi funciona
    'Laguna de Duero' o 'Arroyo de la Encomienda' aunque el PDF los escriba con 'de' en minuscula.
    Si ninguno es conocido, corta por el ultimo ' de ' en minuscula (los municipios suelen venir
    en Title Case: 'Laguna De Duero')."""
    cfg = _CONFIG.get("desplazamiento") or {}
    conocidos = {
        _clave_cat(m) for m in (
            list(cfg.get("municipios_urbanos", []))
            + list((cfg.get("importes_municipio") or {}).keys())
            + list((cfg.get("km_municipios") or {}).keys())
        )
    }
    for m in re.finditer(r"\s+de\s+", bloque, re.IGNORECASE):
        candidato = bloque[m.end():].strip()
        if _clave_cat(candidato) in conocidos:
            return bloque[:m.start()].strip(), candidato
    partes = bloque.rsplit(" de ", 1)
    return (partes[0].strip(), partes[1].strip()) if len(partes) == 2 else (None, None)


def extraer_datos_pdf(pdf_path: Path) -> dict:
    with pdfplumber.open(pdf_path) as pdf:
        texto = "\n".join(page.extract_text() or "" for page in pdf.pages)
    texto = _norm(texto)

    # --- Fecha, hora, nombre, rol ---
    m = re.search(
        r"Con fecha\s+(?:[A-Za-zÁÉÍÓÚáéíóúñÑ]+\s+)?(\d{2}-\d{2}-\d{4})\s+a las\s+(\d{2}:\d{2}),\s+"
        r".+?actuar[aá]\s+como\s+(.+?)\s+entre\s+los\s+equipos",
        texto, re.IGNORECASE,
    )
    if not m:
        raise ValueError(f"No se pudo leer la fecha/rol en {pdf_path.name}")
    fecha_raw, hora, rol = m.groups()
    fecha = datetime.strptime(fecha_raw, "%d-%m-%Y")

    rol_norm = rol.strip().lower()
    if "asistente" in rol_norm:
        tipo_arbitro = "Arbitro Asistente"
    elif "cuarto" in rol_norm:
        tipo_arbitro = "Cuarto Arbitro"
    else:
        tipo_arbitro = "Arbitro Principal"

    # --- Equipos y categoria ---
    try:
        equipo1, equipo2, categoria_raw = separar_equipos_y_categoria(texto)
    except ValueError as e:
        raise ValueError(f"{e} en {pdf_path.name}")
    partido = f"{equipo1} - {equipo2}"
    categoria = limpiar_categoria(categoria_raw)
    _avisar_si_categoria_desconocida(categoria_raw, categoria, pdf_path.name)

    # --- Campo y municipio ("... en el campo <campo> de <municipio>.") ---
    campo = municipio = bloque_campo = None
    mc = re.search(r"tendr[aá]\s+lugar\s+en\s+el\s+campo\s+(.+?)\.\s+Personal\s+designado",
                   texto, re.IGNORECASE)
    if mc:
        bloque_campo = mc.group(1).strip()
        campo, municipio = _separar_campo_municipio(bloque_campo)

    # --- Pagos ---
    def _num(patron):
        mm = re.search(patron, texto)
        if not mm:
            return 0.0
        return float(mm.group(1).replace(",", "."))

    derechos = dietas = desplaz = total = 0.0
    if re.search(r"Derechos arbitrales", texto):
        derechos = _num(r"Derechos arbitrales\s+([\d.,]+)")
        dietas = _num(r"Dietas\s+([\d.,]+)")
        desplaz = _num(r"Desplazamientos\s+([\d.,]+)")
        total = _num(r"Total\s+([\d.,]+)")
    if derechos + dietas + desplaz + total > 0:
        # En el Excel las dietas se apuntan junto al desplazamiento, no en el pago por partido
        pago_partido = round(derechos, 2)
        desplaz = round(desplaz + dietas, 2)
        if not total:
            total = round(pago_partido + desplaz, 2)
    else:
        # Sin tabla de liquidacion (o con todos los importes a 0,00) no hay importes que leer:
        # se calculan con la circular (ver tarifa_pago) o se dejan vacios para rellenarlos a mano
        pago_partido = desplaz = total = None

    return {
        "fecha": fecha,
        "tipo_arbitro": tipo_arbitro,
        "categoria": categoria,
        "partido": partido,
        "pago_partido": pago_partido,
        "desplazamiento": desplaz,
        "total": total,
        "campo": campo,
        "municipio": municipio,
        "bloque_campo": bloque_campo,
        "archivo": pdf_path.name,
    }


# ----------------------------------------------------------------------
# 2. LOCALIZAR / CREAR EL BLOQUE MES DENTRO DEL EXCEL
# ----------------------------------------------------------------------
def _strip_accents(s: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", s)
                    if unicodedata.category(c) != "Mn")


def temporada_de(fecha: datetime) -> str:
    """La temporada de futbol va de agosto a julio. Devuelve p.ej. '26/27'."""
    anio = fecha.year
    if fecha.month >= 8:
        return f"{anio % 100:02d}/{(anio + 1) % 100:02d}"
    return f"{(anio - 1) % 100:02d}/{anio % 100:02d}"


def es_fila_vacia_datos(ws, fila: int) -> bool:
    return all(
        ws.cell(row=fila, column=c).value in (None, "")
        for c in (COL_FECHA, COL_TIPO, COL_CATEGORIA, COL_PARTIDO)
    )


def valor_total_en_fila(ws, fila: int):
    """Normalmente el subtotal esta en la columna Total (G), pero se acepta tambien en
    Desplazamiento (F) por si se escribio a mano en la celda equivocada (nos hemos
    encontrado un caso real asi)."""
    v = ws.cell(row=fila, column=COL_TOTAL).value
    if v not in (None, ""):
        return v
    return ws.cell(row=fila, column=COL_DESPLAZ).value


def encontrar_bloque_temporada(ws, temporada: str):
    """Devuelve (fila_inicio, fila_fin) del bloque de esa temporada.
    fila_fin es la fila justo antes del siguiente 'TEMPORADA' o la ultima fila usada."""
    filas_temporada = []
    for fila in range(1, ws.max_row + 1):
        val = ws.cell(row=fila, column=1).value
        if isinstance(val, str) and val.strip().upper().startswith("TEMPORADA"):
            filas_temporada.append(fila)

    objetivo = None
    for i, fila in enumerate(filas_temporada):
        val = ws.cell(row=fila, column=1).value.strip().upper()
        if temporada in val:
            objetivo = i
            break

    if objetivo is None:
        return None  # esa temporada no existe todavia en el Excel

    inicio = filas_temporada[objetivo]
    fin = (filas_temporada[objetivo + 1] - 1) if objetivo + 1 < len(filas_temporada) else fin_real_de_bloque(ws, inicio)
    return inicio, fin


def encontrar_bloque_mes(ws, inicio: int, fin: int, mes_nombre: str):
    """Busca la fila de cabecera del mes dentro de [inicio, fin]. Devuelve
    (fila_cabecera, fila_subtotal) o None si el mes no existe todavia."""
    for fila in range(inicio, fin + 1):
        val = ws.cell(row=fila, column=1).value
        if isinstance(val, str) and _strip_accents(val.strip().upper()) == mes_nombre:
            # buscar la fila de subtotal: primera fila posterior donde las
            # columnas de datos estan vacias pero la columna Total tiene valor
            for f2 in range(fila + 1, fin + 1):
                if es_fila_vacia_datos(ws, f2) and valor_total_en_fila(ws, f2) not in (None, ""):
                    return fila, f2
            # si no encontramos subtotal, asumimos que el bloque acaba al
            # llegar a la siguiente fila no vacia de mes/temporada, o en 'fin'
            return fila, fin
    return None


class Duplicado(ValueError):
    pass


def _clave_partido(txt: str) -> str:
    """Normaliza un nombre de partido para compararlo: sin tildes, mayusculas ni signos,
    y tratando ' - ' y ' y ' como el mismo separador (asi 'A y B' == 'A - B')."""
    t = _strip_accents(txt).lower()
    t = re.sub(r"\s+(?:-|y)\s+", " ", t)
    return re.sub(r"[^a-z0-9]", "", t)


def _como_fecha(valor):
    """Acepta celdas de fecha reales (datetime) o texto dd/mm/aaaa."""
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, str):
        try:
            return datetime.strptime(valor.strip(), "%d/%m/%Y").date()
        except ValueError:
            return None
    return None


def ya_existe(ws, datos: dict) -> bool:
    """Evita duplicados: misma fecha + mismo partido (ignorando tildes, mayusculas,
    puntuacion y el separador entre equipos), tanto si la fecha es real como texto."""
    fecha = datos["fecha"].date()
    clave = _clave_partido(datos["partido"])
    for fila in range(1, ws.max_row + 1):
        v_partido = ws.cell(row=fila, column=COL_PARTIDO).value
        if not isinstance(v_partido, str):
            continue
        if _como_fecha(ws.cell(row=fila, column=COL_FECHA).value) == fecha \
                and _clave_partido(v_partido) == clave:
            return True
    return False


def _celda_fecha_referencia(ws, fila: int):
    """Busca hacia arriba una fecha ya escrita para copiar su tipo (fecha real o texto)."""
    for f in range(fila - 1, 0, -1):
        c = ws.cell(row=f, column=COL_FECHA)
        if isinstance(c.value, datetime) or _como_fecha(c.value) is not None:
            return c
    return None


def _tiene_contenido(ws, fila: int) -> bool:
    return any(ws.cell(row=fila, column=c).value not in (None, "") for c in range(1, COL_PAGADO + 1))


def fin_real_de_bloque(ws, inicio: int, limite: int = 5000) -> int:
    """Encuentra donde acaba realmente un bloque de temporada, caminando hacia
    ADELANTE desde su cabecera (no hacia atras desde el final absoluto de la
    hoja, que puede tener restos de formato o datos sueltos muy por debajo y
    engañar al calculo). Se detiene tras varias filas seguidas sin nada
    reconocible (cabecera de mes, fila de datos o subtotal)."""
    ultimo = inicio
    vacias_seguidas = 0
    tope = min(ws.max_row, inicio + limite)
    for f in range(inicio + 1, tope + 1):
        if _es_cabecera_mes(ws, f) or _es_subtotal(ws, f) or _es_fila_datos(ws, f) or _tiene_contenido(ws, f):
            ultimo = f
            vacias_seguidas = 0
        else:
            vacias_seguidas += 1
            if vacias_seguidas >= 25:
                break
    return ultimo


def limpiar_filas_fantasma(ws):
    """Detecta y elimina restos de celdas sueltas muy por debajo de los datos reales
    (p. ej. algo escrito por error cerca del final absoluto de la hoja, algo que Excel
    o OneDrive pueden dejar sin que se note). Sin esto, insertar una fila nueva obligaria
    a desplazar tambien esos restos y podria fallar o ser lentisimo. Solo cuentan como
    "datos reales" las filas con la forma esperada (cabecera de mes, fila con fecha valida
    o subtotal); una celda cualquiera con cualquier valor no cuela como un partido."""
    try:
        filas_reales = sorted({r for (r, c) in ws._cells.keys()})
    except AttributeError:
        return  # estructura interna no disponible en esta version de openpyxl; se omite
    if not filas_reales:
        return
    ultimo = filas_reales[-1]
    real_max = 0
    for r in filas_reales:
        if _es_cabecera_mes(ws, r) or _es_subtotal(ws, r) or _es_fila_datos(ws, r):
            real_max = r
    if real_max and ultimo > real_max + 50:
        n = ultimo - real_max
        ws.delete_rows(real_max + 1, n)
        logger.warning(
            f"Se han eliminado {n} filas vacías/sueltas que quedaban al final de la hoja "
            f"(hasta la fila {ultimo}); no afecta a tus partidos registrados."
        )


def _fila_previa(ws, desde: int, criterio):
    for f in range(desde, 0, -1):
        if criterio(f):
            return f
    return None


_MESES_SIN_TILDE = [_strip_accents(m) for m in MESES]


def _es_cabecera_mes(ws, f: int) -> bool:
    v = ws.cell(row=f, column=1).value
    return isinstance(v, str) and _strip_accents(v.strip().upper()) in _MESES_SIN_TILDE


def _es_subtotal(ws, f: int) -> bool:
    return es_fila_vacia_datos(ws, f) and valor_total_en_fila(ws, f) not in (None, "")


def _es_fila_datos(ws, f: int) -> bool:
    return _como_fecha(ws.cell(row=f, column=COL_FECHA).value) is not None


def _copiar_estilo_fila(ws, origen, destino: int):
    """Copia fuente, alineacion (ajuste de texto), bordes, relleno y formato numerico A-H."""
    if origen is None:
        return
    for c in range(1, COL_PAGADO + 1):
        o, d = ws.cell(row=origen, column=c), ws.cell(row=destino, column=c)
        if o.has_style:
            d._style = copy(o._style)


# ----------------------------------------------------------------------
# 2b. PROTECCION: algo (formato, o una fila de totales como la tuya) anclado
#     muy al final de la hoja, lejos de tus datos reales
# ----------------------------------------------------------------------
def _extraer_cola_lejana(ws):
    """Si hay celdas con algo escrito muy por debajo de tus datos reales (una fila de
    totales anclada al final de la hoja, un resto de formato, etc.), las retira
    TEMPORALMENTE de la hoja -sin perder su contenido- para que insertar una fila
    cerca de tus datos no tenga que desplazar tambien eso. Se restauran tal cual,
    en la misma posicion, justo antes de guardar (ver _restaurar_cola_lejana)."""
    try:
        filas_reales = sorted({r for (r, c) in ws._cells.keys()})
    except AttributeError:
        return {}
    if not filas_reales:
        return {}
    real_max = 0
    for r in filas_reales:
        # Deliberadamente NO se usa "tiene contenido": una celda con cualquier cosa
        # escrita (incluida la propia cola que buscamos) tambien "tiene contenido",
        # y se colaria como si fuera un dato legitimo. Solo cuenta lo que tiene la
        # forma esperada de tu hoja.
        if _es_cabecera_mes(ws, r) or _es_subtotal(ws, r) or _es_fila_datos(ws, r):
            real_max = r
    if not real_max:
        return {}
    lejanas = [r for r in filas_reales if r > real_max + 50]
    if not lejanas:
        return {}

    guardado = {}
    for r in lejanas:
        for c in range(1, ws.max_column + 1):
            celda = ws.cell(row=r, column=c)
            if celda.value is not None:
                guardado[(r, c)] = celda.value
            celda.value = None
            if (r, c) in ws._cells and ws._cells[(r, c)].value is None and not ws._cells[(r, c)].has_style:
                del ws._cells[(r, c)]

    logger.warning(
        f"Se ha encontrado y conservado (sin borrarlo) algo escrito en la fila {lejanas[0]}, "
        f"muy por debajo de tus datos reales (que acaban sobre la fila {real_max}); es probable "
        f"que sea un total o formula que tenias anclada al final de la hoja. Se retira solo "
        f"mientras se inserta el partido nuevo, y se restaura tal cual antes de guardar."
    )
    return guardado


def _restaurar_cola_lejana(ws, guardado: dict):
    for (r, c), valor in guardado.items():
        ws.cell(row=r, column=c, value=valor)


def insertar_fila(ws, idx: int):
    """ws.insert_rows + desplazar celdas combinadas y alturas de fila, que openpyxl no mueve.
    Solo se tocan filas con algo realmente personalizado (altura fijada u ocultas): en hojas
    donde se aplico formato a toda la columna/fila en algun momento, openpyxl puede "recordar"
    casi un millon de filas vacias, y desplazarlas todas seria lentisimo e incluso se saldria
    del limite de filas de Excel."""
    if idx > 1048566:  # margen de 10 respecto al limite absoluto de una hoja de Excel
        raise RuntimeError(
            "DIAGNOSTICO_FILA_INSERCION: "
            f"idx={idx} calculado casi en el limite absoluto de una hoja de Excel (1048576). "
            "Copia este mensaje completo y envialo; mientras tanto, añade este partido a mano."
        )
    rangos = [r for r in ws.merged_cells.ranges if r.min_row >= idx]
    alturas = {i: (d.height, d.hidden) for i, d in ws.row_dimensions.items()
               if i >= idx and (d.height is not None or d.hidden)}
    if len(alturas) > 2000 or any(r.max_row >= 1048576 for r in rangos):
        raise RuntimeError(
            "DIAGNOSTICO_FILA_INSERCION: "
            f"idx={idx}, ws.max_row={ws.max_row}, filas_con_formato_propio={len(alturas)}, "
            f"celdas_combinadas_a_mover={len(rangos)}, "
            f"rangos_problematicos={[str(r) for r in rangos if r.max_row >= 1048576][:5]}. "
            "La hoja todavia tiene algo anclado casi al final absoluto de Excel que no se ha "
            "podido retirar automaticamente. Copia este mensaje completo y envialo; mientras "
            "tanto, añade este partido a mano."
        )
    ws.insert_rows(idx)
    for r in rangos:
        r.shift(row_shift=1)
    for i in alturas:
        ws.row_dimensions[i].height = None
        ws.row_dimensions[i].hidden = False
    for i, (h, hid) in alturas.items():
        ws.row_dimensions[i + 1].height = h
        ws.row_dimensions[i + 1].hidden = hid


def eliminar_fila(ws, idx: int):
    """ws.delete_rows + desplazar hacia arriba celdas combinadas y alturas de fila."""
    rangos = [r for r in ws.merged_cells.ranges if r.min_row > idx]
    alturas = {i: (d.height, d.hidden) for i, d in ws.row_dimensions.items()
               if i > idx and (d.height is not None or d.hidden)}
    if len(alturas) > 2000:
        raise RuntimeError("DIAGNOSTICO_FILA_ELIMINACION: demasiadas filas con formato propio por debajo; "
                           "revisa el formato de la hoja y arregla este mes a mano.")
    ws.delete_rows(idx)
    for r in rangos:
        r.shift(row_shift=-1)
    for i in alturas:
        ws.row_dimensions[i].height = None
        ws.row_dimensions[i].hidden = False
    for i, (h, hid) in alturas.items():
        ws.row_dimensions[i - 1].height = h
        ws.row_dimensions[i - 1].hidden = hid


_PATRON_TOTAL_SUMA = re.compile(r"^=SUM\(\s*E\d+\s*:\s*F\d+\s*\)$", re.IGNORECASE)
_PATRON_TOTAL_E_MAS_F = re.compile(r"^=E\d+\s*\+\s*F\d+$", re.IGNORECASE)


def _reajustar_formulas_fila(ws, desde: int, hasta: int):
    """Al insertar o borrar filas, openpyxl las mueve pero NO actualiza el texto de sus
    formulas: una fila desplazada seguiria sumando la fila donde estaba antes. Aqui se
    re-apuntan a su propia fila las formulas de 'total por fila' (=SUM(E:F) o =E+F). Otras
    formulas se dejan como estan."""
    e, f = get_column_letter(COL_PAGO_PARTIDO), get_column_letter(COL_DESPLAZ)
    for r in range(desde, hasta + 1):
        celda = ws.cell(row=r, column=COL_TOTAL)
        v = celda.value
        if not isinstance(v, str):
            continue
        if _PATRON_TOTAL_SUMA.match(v.strip()):
            celda.value = f"=SUM({e}{r}:{f}{r})"
        elif _PATRON_TOTAL_E_MAS_F.match(v.strip()):
            celda.value = f"={e}{r}+{f}{r}"


def _comprobar_formulas_debajo(ws, desde: int, hasta: int):
    """openpyxl no actualiza las formulas que quedan por debajo de una fila insertada.
    Si las hay, mejor parar que dejar el Excel con sumas mal apuntadas."""
    for f in range(desde + 1, hasta + 1):
        for c in range(1, COL_PAGADO + 1):
            v = ws.cell(row=f, column=c).value
            if isinstance(v, str) and v.startswith("="):
                raise RuntimeError(
                    "Este partido pertenece a un mes que no es el último de la hoja y hay fórmulas "
                    f"más abajo (fila {f}); para no romperlas, añádelo a mano.")


def crear_temporada(ws, temporada: str) -> int:
    """Crea la cabecera 'TEMPORADA XX/YY' al final de todo lo que haya en la hoja,
    copiando el estilo de la ultima temporada existente (si hay alguna). Devuelve
    la fila de la cabecera nueva, lista para crear el primer mes dentro de ella."""
    filas_temporada = [f for f in range(1, ws.max_row + 1)
                        if isinstance(ws.cell(f, 1).value, str)
                        and ws.cell(f, 1).value.strip().upper().startswith("TEMPORADA")]
    if filas_temporada:
        ref_cab = filas_temporada[-1]
        fin_anterior = fin_real_de_bloque(ws, ref_cab)
        punto = fin_anterior + 1
        insertar_fila(ws, punto)  # fila en blanco de separacion, como entre temporadas existentes
        punto += 1
    else:
        ref_cab = None
        punto = ws.max_row + 1 if _tiene_contenido(ws, ws.max_row) else max(ws.max_row, 1)
    insertar_fila(ws, punto)
    ws.cell(row=punto, column=1, value=f"TEMPORADA {temporada}")
    _copiar_estilo_fila(ws, ref_cab, punto)
    if ref_cab is not None:
        for r in list(ws.merged_cells.ranges):
            if r.min_row == r.max_row == ref_cab and r.min_col == 1:
                ws.merge_cells(start_row=punto, start_column=1, end_row=punto, end_column=r.max_col)
                break
    logger.warning(f"Se ha creado automaticamente la cabecera 'TEMPORADA {temporada}' en la fila {punto}.")
    return punto


def _redondear(valor) -> float:
    """Redondeo comercial a 2 decimales (18,295 -> 18,30), sin los errores del float."""
    return float(Decimal(str(valor)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def tarifa_pago(temporada: str, categoria: str, tipo_arbitro: str):
    """Pago por partido segun la circular de tarifas (config.json, clave "tarifas").
    Arbitro principal = columna ARBITRO. Asistente = columna ASISTENTES / 2, porque la
    circular da el total a repartir entre los dos asistentes. La columna ORG.ARB. no cuenta.
    Devuelve (importe o None, nota)."""
    tabla = _CONFIG.get("tarifas", {}).get(temporada)
    if not tabla:
        return None, f"no hay tarifas de la temporada {temporada} en config.json"
    k = _clave_cat(categoria)
    for nombre, t in tabla.items():
        if _clave_cat(nombre) != k:
            continue
        if tipo_arbitro == "Arbitro Principal":
            v = t.get("arbitro")
            if v is None:
                return None, f"la circular no fija tarifa de arbitro en {categoria}"
            return _redondear(v), f"tarifa {temporada}: arbitro {v}"
        if tipo_arbitro == "Arbitro Asistente":
            v = t.get("asistentes")
            if v is None:
                return None, f"la circular no fija tarifa de asistentes en {categoria}"
            return _redondear(Decimal(str(v)) / 2), f"tarifa {temporada}: asistentes {v} / 2"
        return None, f"no hay tarifa definida para el rol {tipo_arbitro}"
    return None, f"la categoria '{categoria}' no esta en las tarifas de {temporada}"


def _dieta_asistente(km: float, categoria: str, cfg: dict):
    """Resarcimiento de gastos (dieta) de un asistente a mas de 20 km, por tramos de distancia
    (config "tramos_dieta": [[km_maximo, importe], ...]). En los campeonatos regionales de edad
    se paga solo un porcentaje (config "categorias_dieta_reducida" y "porcentaje_dieta_reducida").
    Devuelve (importe o None, nota)."""
    tramos = sorted(cfg.get("tramos_dieta") or [])
    base = next((float(imp) for tope, imp in tramos if km <= tope), None)
    if base is None:
        return None, f"{km:g} km no entra en los tramos de dietas de config.json"
    reducidas = {_clave_cat(c) for c in cfg.get("categorias_dieta_reducida", [])}
    if _clave_cat(categoria) in reducidas:
        pct = Decimal(str(cfg.get("porcentaje_dieta_reducida", 0.35)))
        return _redondear(Decimal(str(base)) * pct), f"dieta {base:g} € x {pct:g} (campeonato regional de edad)"
    return _redondear(base), f"dieta {base:g} €"


def importe_desplazamiento(tipo_arbitro: str, campo, municipio, bloque_campo=None, categoria=""):
    """Desplazamiento segun config.json (clave "desplazamiento"). Solo se calcula lo que esta
    claro: campos a 20 km o menos de la capital (circular 12.4: 3 EUR en el casco urbano,
    5 EUR hasta 10 km, 15 EUR de 11 a 20 km). Mas lejos o municipio desconocido -> None,
    para que lo pongas a mano. Devuelve (importe o None, nota)."""
    cfg = _CONFIG.get("desplazamiento")
    if not cfg:
        return None, "no hay reglas de desplazamiento en config.json"
    if not municipio:
        return None, "no se pudo leer el municipio del campo en el PDF"
    mun, cam = _clave_cat(municipio), _clave_cat(campo or "")
    norm = lambda d: {_clave_cat(k): v for k, v in (cfg.get(d) or {}).items()}
    campos, importes, kms = norm("campos_importe"), norm("importes_municipio"), norm("km_municipios")
    urbanos = {_clave_cat(m) for m in cfg.get("municipios_urbanos", [])}

    if cam and cam in campos:
        local, donde = float(campos[cam]), f"campo {campo}"
    elif mun in urbanos:
        local, donde = float(cfg.get("importe_urbano", 3.0)), f"{municipio}, casco urbano"
    elif mun in importes:
        local, donde = float(importes[mun]), municipio
    elif mun in kms:
        km = float(kms[mun])
        if km > 20:
            if tipo_arbitro == "Arbitro Asistente":
                # el asistente va en el coche del principal: solo cobra la dieta del tramo
                dieta, nota = _dieta_asistente(km, categoria, cfg)
                if dieta is not None:
                    return dieta, f"{nota} ({municipio}, {km:g} km, asistente)"
            return None, (f"{municipio} esta a mas de 20 km ({km:g}): calcula a mano el "
                          f"desplazamiento y las dietas (circular, apartados 12.3 y 12.4)")
        local, donde = (5.0 if km <= 10 else 15.0), f"{municipio}, {km:g} km"
    else:
        return None, (f"'{municipio}' no tiene datos de desplazamiento (el PDF dice: "
                      f"'{bloque_campo or campo}'): anade el municipio completo en config.json "
                      f"(km_municipios o importes_municipio)")

    if tipo_arbitro == "Arbitro Principal":
        return local, f"desplazamiento {local:.2f} € ({donde})"
    if tipo_arbitro == "Arbitro Asistente":
        a = float(cfg.get("asistente_local", 0.0))
        return a, f"desplazamiento {a:.2f} € (asistente, {donde})"
    return None, f"desplazamiento no definido para el rol {tipo_arbitro}"


# Solo en estas categorias (cuyo PDF no trae importes) se copia el pago del ultimo partido
# anterior que ya tengas relleno. En el resto, el importe sale siempre del PDF. Se compara
# sin tildes ni mayusculas y por el principio del nombre. Se define en config.json
# ("categorias_pago_autocompletado"); si no esta, no se autocompleta nada.
CATEGORIAS_PAGO_AUTOCOMPLETADO = tuple(_CONFIG.get("categorias_pago_autocompletado", []))


def _admite_pago_autocompletado(categoria: str) -> bool:
    k = _clave_cat(categoria)
    return any(k.startswith(_clave_cat(c)) for c in CATEGORIAS_PAGO_AUTOCOMPLETADO)


def _buscar_pago_previo(ws, categoria: str, tipo_arbitro: str, excluir_fila: int):
    """Busca (de abajo arriba) el ultimo partido de la misma categoria y el mismo rol que ya
    tenga 'Pago por Partido' relleno con un numero > 0. Devuelve (pago, fila) o (None, None).
    Solo se copia el pago por partido: el desplazamiento depende del campo y no se adivina."""
    cat, rol = _clave_cat(categoria), _clave_cat(tipo_arbitro)
    try:
        filas = sorted({r for (r, _c) in ws._cells.keys()}, reverse=True)
    except AttributeError:
        filas = range(ws.max_row, 0, -1)
    for fila in filas:
        if fila == excluir_fila:
            continue
        c_val = ws.cell(row=fila, column=COL_CATEGORIA).value
        t_val = ws.cell(row=fila, column=COL_TIPO).value
        p_val = ws.cell(row=fila, column=COL_PAGO_PARTIDO).value
        if not (isinstance(c_val, str) and isinstance(t_val, str)):
            continue
        if _clave_cat(c_val) == cat and _clave_cat(t_val) == rol \
                and isinstance(p_val, (int, float)) and not isinstance(p_val, bool) and p_val > 0:
            return round(float(p_val), 2), fila
    return None, None


def insertar_registro(ws, datos: dict):
    if ya_existe(ws, datos):
        raise Duplicado("Este partido ya está registrado en el Excel (misma fecha y equipos); se omite.")

    temporada = temporada_de(datos["fecha"])
    mes_nombre = _strip_accents(MESES[datos["fecha"].month - 1])

    bloque_temp = encontrar_bloque_temporada(ws, temporada)
    if bloque_temp is None:
        cab_temporada = crear_temporada(ws, temporada)
        inicio, fin = cab_temporada, cab_temporada
    else:
        inicio, fin = bloque_temp

    bloque_mes = encontrar_bloque_mes(ws, inicio, fin, mes_nombre)
    fecha = datos["fecha"].date()

    if bloque_mes is not None:
        cab_mes, fila_subtotal = bloque_mes
        _comprobar_formulas_debajo(ws, fila_subtotal, fin)  # antes de tocar nada
        # Compacta las filas vacias del mes (p. ej. las que deja la tecla Supr al borrar un partido)
        for r in range(fila_subtotal - 1, cab_mes, -1):
            if not _tiene_contenido(ws, r):
                eliminar_fila(ws, r)
                fila_subtotal -= 1
                fin -= 1
        # Posicion cronologica dentro del mes (si no hay ninguna posterior, justo antes del subtotal)
        fila_nueva = fila_subtotal
        for r in range(cab_mes + 1, fila_subtotal):
            d = _como_fecha(ws.cell(row=r, column=COL_FECHA).value)
            if d and d > fecha:
                fila_nueva = r
                break
        ref_dat = (_fila_previa(ws, fila_nueva - 1, lambda f: _es_fila_datos(ws, f))
                   or next((f for f in range(fila_nueva, fila_subtotal) if _es_fila_datos(ws, f)), None))
        insertar_fila(ws, fila_nueva)
        fila_subtotal += 1  # el subtotal se desplaza una fila hacia abajo
        if ref_dat is not None and ref_dat >= fila_nueva:
            ref_dat += 1
        _copiar_estilo_fila(ws, ref_dat, fila_nueva)
    else:
        # El mes no existe aun: se crea justo despues de la ultima fila con contenido del bloque
        punto = fin + 1 if _tiene_contenido(ws, fin) else fin
        _comprobar_formulas_debajo(ws, punto - 1, fin)
        ref_cab = _fila_previa(ws, punto - 1, lambda f: _es_cabecera_mes(ws, f))
        ref_dat = _fila_previa(ws, punto - 1, lambda f: _es_fila_datos(ws, f))
        ref_sub = _fila_previa(ws, punto - 1, lambda f: _es_subtotal(ws, f))
        for _ in range(3):  # cabecera del mes, fila de datos, subtotal
            insertar_fila(ws, punto)
        cab_mes, fila_nueva, fila_subtotal = punto, punto + 1, punto + 2
        ws.cell(row=cab_mes, column=1, value=MESES[datos["fecha"].month - 1])
        _copiar_estilo_fila(ws, ref_cab, cab_mes)
        _copiar_estilo_fila(ws, ref_dat, fila_nueva)
        _copiar_estilo_fila(ws, ref_sub, fila_subtotal)
        if ref_cab is not None:  # replica la combinacion de celdas de la cabecera (p. ej. A:H centrada)
            for r in list(ws.merged_cells.ranges):
                if r.min_row == r.max_row == ref_cab and r.min_col == 1:
                    ws.merge_cells(start_row=cab_mes, start_column=1, end_row=cab_mes, end_column=r.max_col)
                    break

    # --- Escribimos los datos de la nueva fila ---
    ref = _celda_fecha_referencia(ws, fila_nueva)
    if ref is not None and isinstance(ref.value, datetime):
        # tu hoja usa fechas reales: escribimos otra fecha real con el mismo formato
        celda = ws.cell(row=fila_nueva, column=COL_FECHA, value=datos["fecha"])
        celda.number_format = ref.number_format
    else:
        ws.cell(row=fila_nueva, column=COL_FECHA, value=datos["fecha"].strftime("%d/%m/%Y"))
    ws.cell(row=fila_nueva, column=COL_TIPO, value=datos["tipo_arbitro"])
    ws.cell(row=fila_nueva, column=COL_CATEGORIA, value=datos["categoria"])
    ws.cell(row=fila_nueva, column=COL_PARTIDO, value=datos["partido"])
    if datos["total"] is None:
        # Sin importes en el PDF. Total es siempre una formula, asi se calcula solo cuando
        # rellenes lo que falte a mano. Solo en las categorias de la config, si ya hay un partido anterior
        # de la misma categoria y rol con pago, se copia ese pago; el desplazamiento queda vacio.
        e, f = get_column_letter(COL_PAGO_PARTIDO), get_column_letter(COL_DESPLAZ)
        notas, pendiente = [], []
        # Pago por partido: 1) tarifa de la circular; 2) si no esta, copia del ultimo partido igual
        pago, nota_pago = tarifa_pago(temporada, datos["categoria"], datos["tipo_arbitro"])
        if pago is not None:
            notas.append(f"pago {pago:.2f} € ({nota_pago})")
        else:
            pago, fila_origen = (
                _buscar_pago_previo(ws, datos["categoria"], datos["tipo_arbitro"], fila_nueva)
                if _admite_pago_autocompletado(datos["categoria"]) else (None, None))
            if pago is not None:
                notas.append(f"pago {pago:.2f} € copiado de la fila {fila_origen}")
            else:
                pendiente.append(f"pago por partido ({nota_pago})")
        desp, nota_desp = importe_desplazamiento(datos["tipo_arbitro"], datos.get("campo"), datos.get("municipio"), datos.get("bloque_campo"), datos["categoria"])
        if desp is not None:
            notas.append(nota_desp)
        else:
            pendiente.append(f"desplazamiento ({nota_desp})")
        if pago is not None:
            ws.cell(row=fila_nueva, column=COL_PAGO_PARTIDO, value=pago)
            datos["pago_partido"] = pago
        if desp is not None:
            ws.cell(row=fila_nueva, column=COL_DESPLAZ, value=desp)
            datos["desplazamiento"] = desp
        ws.cell(row=fila_nueva, column=COL_TOTAL, value=f"=SUM({e}{fila_nueva}:{f}{fila_nueva})")
        datos["nota_importes"] = "; ".join(notas)
        datos["pendiente"] = pendiente
    else:
        ws.cell(row=fila_nueva, column=COL_PAGO_PARTIDO, value=datos["pago_partido"])
        ws.cell(row=fila_nueva, column=COL_DESPLAZ, value=datos["desplazamiento"])
        ws.cell(row=fila_nueva, column=COL_TOTAL, value=datos["total"])
    # Pagado se deja en blanco: aun no se ha cobrado en la fecha de designacion

    # Las filas desplazadas conservan el texto de su formula: se re-apuntan a su propia fila
    _reajustar_formulas_fila(ws, cab_mes + 1, fila_subtotal - 1)

    # --- Recalculamos el subtotal del mes con una formula (autoactualizable) ---
    col_letra = get_column_letter(COL_TOTAL)
    formula = f"=SUM({col_letra}{cab_mes + 1}:{col_letra}{fila_subtotal - 1})"
    ws.cell(row=fila_subtotal, column=COL_TOTAL, value=formula)

    return fila_nueva


# ----------------------------------------------------------------------
# 3. PROGRAMA PRINCIPAL
# ----------------------------------------------------------------------
def procesar(pdf_paths, excel_path: Path, in_place: bool):
    if not _CONFIG:
        logger.warning("No se ha encontrado config.json: se usan valores por defecto (sin alias de "
                       "categorias ni autocompletado de pagos). Copia config.ejemplo.json como config.json.")
    wb = load_workbook(excel_path)
    ws = wb[HOJA] if HOJA else wb.active
    cola_guardada = _extraer_cola_lejana(ws)

    # Se leen todos los PDFs y se procesan por FECHA de partido (no por nombre de archivo): asi
    # los meses se crean en orden cronologico y los partidos entran de mas antiguo a mas reciente.
    leidos = []
    for pdf_path in pdf_paths:
        try:
            leidos.append((pdf_path, extraer_datos_pdf(pdf_path)))
        except Exception as e:
            logger.error(f"[ERROR] {pdf_path.name}: {e}")
    leidos.sort(key=lambda par: par[1]["fecha"])

    insertados = []
    for pdf_path, datos in leidos:
        try:
            fila = insertar_registro(ws, datos)
            insertados.append((pdf_path.name, fila, datos))
            if datos["total"] is not None:
                importe_txt = f"{datos['total']:.2f} €"
            else:
                importe_txt = datos.get("nota_importes") or "importes sin calcular"
                if datos.get("pendiente"):
                    importe_txt += " | PENDIENTE: " + "; ".join(datos["pendiente"])
            logger.info(f"[OK] {pdf_path.name} -> fila {fila}: "
                        f"{datos['fecha'].strftime('%d/%m/%Y')} | {datos['partido']} | {importe_txt}")
            if datos["total"] is None and datos.get("pendiente"):
                aviso = (f"{datos['partido']} ({datos['fecha'].strftime('%d/%m/%Y')}): rellena a mano en el "
                         f"Excel (fila {fila}): " + "; ".join(datos["pendiente"]))
                logger.warning(aviso)
                avisar(aviso)
        except Duplicado:
            logger.info(f"[YA REGISTRADO] {pdf_path.name}")
        except Exception as e:
            logger.error(f"[ERROR] {pdf_path.name}: {e}")

    if cola_guardada:
        _restaurar_cola_lejana(ws, cola_guardada)

    if not insertados:
        # Sin cambios no se guarda nada: el archivo de disco queda intacto (y con --in-place
        # no se reescribe tu Excel ni se hace copia de seguridad en cada arranque).
        logger.info("No se ha insertado ningun registro nuevo.")
        return

    if in_place:
        destino = excel_path
    else:
        destino = excel_path.with_name(excel_path.stem + "_actualizado" + excel_path.suffix)

    try:
        if in_place:
            # copia de seguridad antes de sobrescribir tu Excel real
            shutil.copy2(excel_path, excel_path.with_name(excel_path.stem + "_backup" + excel_path.suffix))
        wb.save(destino)
    except PermissionError:
        msg = ("No se han podido guardar las designaciones. Cierra el Excel; "
               "se añadirán en la próxima ejecución.")
        logger.error(msg)
        avisar(msg)
        sys.exit(1)
    logger.info(f"Guardado en: {destino}")


def main():
    ap = argparse.ArgumentParser(description="Actualiza el Excel de arbitrajes desde PDFs de designacion.")
    ap.add_argument("--pdf", type=str, help="Ruta a un PDF de designacion")
    ap.add_argument("--carpeta", type=str, help="Ruta a una carpeta con varios PDFs")
    ap.add_argument("--excel", type=str, required=True, help="Ruta a tu Excel de partidos arbitrados")
    ap.add_argument("--in-place", action="store_true",
                     help="Sobrescribe el Excel original en vez de crear una copia *_actualizado.xlsx")
    args = ap.parse_args()
    configurar_logging(Path(__file__).resolve().parent)

    if not args.pdf and not args.carpeta:
        ap.error("Debes indicar --pdf o --carpeta")

    if args.pdf:
        pdf_paths = [Path(args.pdf)]
    else:
        pdf_paths = sorted(Path(args.carpeta).glob("*.pdf"))
        if not pdf_paths:
            logger.error("No se han encontrado PDFs en esa carpeta.")
            sys.exit(1)

    procesar(pdf_paths, Path(args.excel), args.in_place)


if __name__ == "__main__":
    main()