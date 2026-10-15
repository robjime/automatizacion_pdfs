#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
descargar_designaciones_gmail.py
================================

Se conecta a tu Gmail (solo lectura), busca correos con PDFs de
"Designación de Árbitro", los descarga a una carpeta y, si quieres,
actualiza tu Excel llamando a actualizar_excel_arbitro.py.

USO
---
Solo descargar los PDFs nuevos:
    python descargar_designaciones_gmail.py --carpeta "Designaciones"

Descargar y actualizar el Excel (crea copia *_actualizado.xlsx):
    python descargar_designaciones_gmail.py --carpeta "Designaciones" --excel "partidos_arbitrados.xlsx"

Igual, pero escribiendo directamente sobre tu Excel:
    python descargar_designaciones_gmail.py --carpeta "Designaciones" --excel "partidos_arbitrados.xlsx" --in-place

La primera vez se abrirá el navegador para que autorices el acceso (solo
lectura). Sigue la guía CONFIGURAR_GMAIL.md para conseguir credentials.json.

DEPENDENCIAS
------------
    pip install google-api-python-client google-auth-oauthlib pdfplumber openpyxl plyer
"""

import argparse
import base64
import io
import json
import re
import sys
from pathlib import Path

import pdfplumber
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build

from utilidades import activar_avisos, avisar, cargar_config, configurar_logging, logger

# ----------------------------------------------------------------------
# CONFIGURACION
# ----------------------------------------------------------------------
SCOPES = ["https://www.googleapis.com/auth/gmail.readonly"]  # solo lectura

# El filtro de busqueda de Gmail (remitente, asunto...) se define en config.json, clave
# "gmail_query" (ver config.ejemplo.json). Los PDFs que no sean designaciones se descartan
# despues por su contenido (ver es_designacion).

CREDENTIALS_FILE = "credentials.json"   # lo descargas de Google Cloud (ver guía)
TOKEN_FILE = "token.json"               # se crea solo tras la primera autorización
ESTADO_FILE = "gmail_procesados.json"   # recuerda qué adjuntos ya se revisaron


# ----------------------------------------------------------------------
# AUTENTICACION
# ----------------------------------------------------------------------
def autenticar(base: Path, interactivo: bool = True):
    token_path = base / TOKEN_FILE
    cred_path = base / CREDENTIALS_FILE
    creds = None
    if token_path.exists():
        creds = Credentials.from_authorized_user_file(str(token_path), SCOPES)
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            if not interactivo:
                msg = ("La autorización de Gmail ha caducado. Ejecuta "
                       "descargar_designaciones_gmail.py a mano (sin --auto) para volver a autorizar.")
                logger.error(msg)
                avisar(msg)
                sys.exit(1)
            if not cred_path.exists():
                logger.error(f"No encuentro {cred_path}. Sigue CONFIGURAR_GMAIL.md primero.")
                sys.exit(1)
            flow = InstalledAppFlow.from_client_secrets_file(str(cred_path), SCOPES)
            creds = flow.run_local_server(port=0)
        token_path.write_text(creds.to_json())
    return build("gmail", "v1", credentials=creds)


# ----------------------------------------------------------------------
# UTILIDADES
# ----------------------------------------------------------------------
def _texto_pdf(pdf_bytes: bytes) -> str:
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            return " ".join((p.extract_text() or "") for p in pdf.pages).lower()
    except Exception:
        return ""


def es_designacion(texto: str) -> bool:
    """Comprueba que el PDF es realmente una designación arbitral."""
    # Unos formatos de PDF traen tabla de liquidacion y otros no, pero ambos dicen "actuara como".
    return ("designaci" in texto and "rbitro" in texto
            and ("liquidaci" in texto or re.search(r"actuar[aá]\s+como", texto) is not None))


def es_provisional(texto: str) -> bool:
    """Los asistentes aun sin asignar vienen como 'PENDIENTE DESIGNACIÓN'. La Federación
    reenvia despues el PDF definitivo con los nombres, con otro numero de designacion."""
    return "pendiente designaci" in texto


def iterar_adjuntos_pdf(payload):
    """Recorre recursivamente las partes de un mensaje y devuelve los PDFs."""
    for part in payload.get("parts", []) or []:
        yield from iterar_adjuntos_pdf(part)
    nombre = payload.get("filename", "")
    if nombre.lower().endswith(".pdf"):
        yield nombre, payload.get("body", {})


def descargar_bytes(service, msg_id: str, body: dict) -> bytes:
    if body.get("data"):
        return base64.urlsafe_b64decode(body["data"])
    att = service.users().messages().attachments().get(
        userId="me", messageId=msg_id, id=body["attachmentId"]).execute()
    return base64.urlsafe_b64decode(att["data"])


def nombre_libre(carpeta: Path, nombre: str, msg_id: str) -> Path:
    destino = carpeta / nombre
    if destino.exists():
        destino = carpeta / f"{msg_id}_{nombre}"
    return destino


def listar_mensajes(service, query: str):
    ids, token = [], None
    while True:
        resp = service.users().messages().list(
            userId="me", q=query, pageToken=token).execute()
        ids += [m["id"] for m in resp.get("messages", [])]
        token = resp.get("nextPageToken")
        if not token:
            return ids


# ----------------------------------------------------------------------
# DESCARGA
# ----------------------------------------------------------------------
def resolver_query(arg_query):
    """La consulta de Gmail sale de --query o, si no, de config.json. Sin ninguna de las dos
    se aborta con un mensaje claro (mejor que no hacer nada en silencio)."""
    query = arg_query or cargar_config().get("gmail_query")
    if not query:
        msg = ("Falta 'gmail_query' en config.json (copia config.ejemplo.json como config.json "
               "y editalo con tu remitente).")
        logger.error(msg)
        avisar(msg)
        sys.exit(1)
    return query


def descargar_designaciones(service, carpeta: Path, estado_path: Path, query: str):
    carpeta.mkdir(parents=True, exist_ok=True)
    estado = set(json.loads(estado_path.read_text())) if estado_path.exists() else set()

    nuevos = []
    for msg_id in listar_mensajes(service, query):
        msg = service.users().messages().get(userId="me", id=msg_id, format="full").execute()
        for nombre, body in iterar_adjuntos_pdf(msg["payload"]):
            clave = f"{msg_id}:{nombre}"
            if clave in estado:
                continue
            pdf_bytes = descargar_bytes(service, msg_id, body)
            estado.add(clave)  # se marca aunque no se guarde, para no repetirlo
            texto = _texto_pdf(pdf_bytes)
            if not es_designacion(texto):
                continue
            if es_provisional(texto):
                logger.info(f"[PROVISIONAL, omitido] {nombre} (msg {msg_id}) "
                            f"- falta asignar árbitro/s asistente/s, llegará un PDF definitivo")
                continue
            destino = nombre_libre(carpeta, nombre, msg_id)
            destino.write_bytes(pdf_bytes)
            nuevos.append(destino)
            logger.info(f"[DESCARGADO] {destino.name}")

    estado_path.write_text(json.dumps(sorted(estado)))
    limpiar_provisionales(carpeta)
    return nuevos


def limpiar_provisionales(carpeta: Path):
    """Borra de la carpeta cualquier PDF provisional que se hubiera guardado antes de
    este filtro (por ejemplo, en una ejecución con una versión anterior del script)."""
    for pdf_path in carpeta.glob("*.pdf"):
        texto = _texto_pdf(pdf_path.read_bytes())
        if es_designacion(texto) and es_provisional(texto):
            pdf_path.unlink()
            logger.info(f"[PROVISIONAL, borrado] {pdf_path.name}")


def main():
    ap = argparse.ArgumentParser(description="Descarga designaciones desde Gmail y actualiza el Excel.")
    ap.add_argument("--carpeta", required=True, help="Carpeta donde guardar los PDFs")
    ap.add_argument("--excel", help="Si lo indicas, actualiza este Excel con los PDFs nuevos")
    ap.add_argument("--in-place", action="store_true", help="Sobrescribe el Excel original")
    ap.add_argument("--auto", action="store_true",
                    help="Modo desatendido (tarea programada): nunca abre el navegador")
    ap.add_argument("--query", default=None, help="Filtro de búsqueda de Gmail (por defecto, el de config.json)")
    args = ap.parse_args()

    base = Path(__file__).resolve().parent  # credentials/token junto al script
    configurar_logging(base)
    if args.auto:
        activar_avisos()
    query = resolver_query(args.query)
    service = autenticar(base, interactivo=not args.auto)
    nuevos = descargar_designaciones(service, Path(args.carpeta), base / ESTADO_FILE, query)

    if nuevos:
        logger.info(f"{len(nuevos)} designación(es) nueva(s) descargada(s).")
    else:
        logger.info("No hay designaciones nuevas en Gmail.")

    if args.excel:
        # Se revisan TODOS los PDFs de la carpeta; los ya registrados se omiten solos.
        # Así, si el Excel estaba abierto en una ejecución, nada se pierde.
        from actualizar_excel_arbitro import procesar
        procesar(sorted(Path(args.carpeta).glob("*.pdf")), Path(args.excel), args.in_place)


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception:
        logger.exception("Error inesperado")
        avisar("Error inesperado. Revisa log_designaciones.log")
        sys.exit(1)
