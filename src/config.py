"""Configuración general, rutas y constantes de la aplicación."""

from __future__ import annotations

import sys
from pathlib import Path

APP_NAME = "Generador de Recibos de Sueldo"
APP_VERSION = "1.0.0"

MONTHS_ES = {
    1: "ENERO",
    2: "FEBRERO",
    3: "MARZO",
    4: "ABRIL",
    5: "MAYO",
    6: "JUNIO",
    7: "JULIO",
    8: "AGOSTO",
    9: "SEPTIEMBRE",
    10: "OCTUBRE",
    11: "NOVIEMBRE",
    12: "DICIEMBRE",
}

MONTH_NAME_TO_NUMBER = {
    "ENERO": 1,
    "ENE": 1,
    "FEBRERO": 2,
    "FEB": 2,
    "MARZO": 3,
    "MAR": 3,
    "ABRIL": 4,
    "ABR": 4,
    "MAYO": 5,
    "MAY": 5,
    "JUNIO": 6,
    "JUN": 6,
    "JULIO": 7,
    "JUL": 7,
    "AGOSTO": 8,
    "AGO": 8,
    "SEPTIEMBRE": 9,
    "SETIEMBRE": 9,
    "SEP": 9,
    "SET": 9,
    "OCTUBRE": 10,
    "OCT": 10,
    "NOVIEMBRE": 11,
    "NOV": 11,
    "DICIEMBRE": 12,
    "DIC": 12,
}


def get_app_base_dir() -> Path:
    """Devuelve la carpeta base donde se guardan RECIBOS y datos persistentes.

    Cuando corre como ejecutable (.exe con PyInstaller), usa la carpeta donde
    está ubicado el .exe para que los recibos y el historial sean siempre
    visibles y portables junto al programa.
    """
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def get_resource_dir() -> Path:
    """Devuelve la carpeta de recursos empaquetados (íconos, etc.)."""
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS)
    return Path(__file__).resolve().parent.parent


def get_recibos_root_dir() -> Path:
    """Carpeta raíz donde se organizan los PDFs: RECIBOS/<AÑO>/<MES>/."""
    path = get_app_base_dir() / "RECIBOS"
    path.mkdir(parents=True, exist_ok=True)
    return path


def get_data_dir() -> Path:
    """Carpeta para base de datos de historial y archivos temporales."""
    path = get_app_base_dir() / "data"
    path.mkdir(parents=True, exist_ok=True)
    return path


def get_history_db_path() -> Path:
    """Ruta de la base de datos SQLite del historial de recibos."""
    return get_data_dir() / "historial_recibos.db"


def get_temp_preview_dir() -> Path:
    """Carpeta temporal para vistas previas antes de confirmar generación."""
    path = get_data_dir() / "preview_temp"
    path.mkdir(parents=True, exist_ok=True)
    return path
