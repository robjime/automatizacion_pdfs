# -*- coding: utf-8 -*-
"""
utilidades.py - logging con rotacion y avisos emergentes (Windows).
Debe estar en la misma carpeta que los otros dos scripts.

Dependencia opcional para el aviso en la esquina de la pantalla:
    pip install plyer
Sin plyer, en Windows se usa una ventana de aviso normal (ctypes).
"""
import json
import logging
import os
import sys
from logging.handlers import RotatingFileHandler
from pathlib import Path

logger = logging.getLogger("designaciones")
_notificar = False


def configurar_logging(base: Path):
    """Log en 'log_designaciones.log' con fecha/hora en cada linea.
    Rota al llegar a 5 MB y conserva 3 archivos antiguos (maximo ~20 MB)."""
    if logger.handlers:
        return
    logger.setLevel(logging.INFO)
    fmt = logging.Formatter("%(asctime)s [%(levelname)s] %(message)s", "%Y-%m-%d %H:%M:%S")
    fh = RotatingFileHandler(base / "log_designaciones.log", maxBytes=5 * 1024 * 1024,
                             backupCount=3, encoding="utf-8")
    fh.setFormatter(fmt)
    logger.addHandler(fh)
    if sys.stdout is not None:
        sh = logging.StreamHandler(sys.stdout)
        sh.setFormatter(logging.Formatter("%(message)s"))
        logger.addHandler(sh)


def cargar_config(base: Path = None) -> dict:
    """Lee 'config.json' (junto a los scripts) con los datos personales: remitente de Gmail,
    categorias, etc. Devuelve {} si no existe o no es valido. Ese archivo NO se sube a git;
    en el repositorio solo va 'config.ejemplo.json'."""
    ruta = (base or Path(__file__).resolve().parent) / "config.json"
    if not ruta.exists():
        return {}
    try:
        return json.loads(ruta.read_text(encoding="utf-8"))
    except (OSError, ValueError) as e:
        logger.error(f"No se pudo leer {ruta.name}: {e}")
        return {}


def activar_avisos():
    """Se llama en modo --auto: a partir de aqui, los errores importantes avisan en pantalla."""
    global _notificar
    _notificar = True


def avisar(mensaje: str, titulo: str = "Designaciones arbitro"):
    """Aviso emergente. Nunca lanza excepciones: un fallo al avisar no debe romper el script."""
    if not _notificar:
        return
    try:
        from plyer import notification
        notification.notify(title=titulo, message=mensaje, app_name="Designaciones", timeout=15)
        return
    except Exception:
        pass
    if os.name == "nt":
        try:
            import ctypes
            # 0x40 = icono informacion, 0x40000 = siempre visible encima
            ctypes.windll.user32.MessageBoxW(0, mensaje, titulo, 0x40 | 0x40000)
        except Exception:
            pass
