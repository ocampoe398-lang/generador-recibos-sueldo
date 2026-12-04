"""Script de compilación para generar el ejecutable Windows (.exe) con PyInstaller."""

from __future__ import annotations

import subprocess
import sys
from pathlib import Path

from src.os_utils import ensure_app_icon

PROJECT_ROOT = Path(__file__).resolve().parent
ICON_PATH = PROJECT_ROOT / "assets" / "app_icon.ico"

# Módulos pesados no utilizados por la aplicación para mantener el .exe compacto y rápido
EXCLUDED_MODULES = [
    "PySide6.QtWebEngineCore",
    "PySide6.QtWebEngineWidgets",
    "PySide6.QtWebEngineQuick",
    "PySide6.QtWebChannel",
    "PySide6.QtQuick",
    "PySide6.QtQuickWidgets",
    "PySide6.QtQml",
    "PySide6.Qt3DCore",
    "PySide6.Qt3DRender",
    "PySide6.Qt3DInput",
    "PySide6.Qt3DLogic",
    "PySide6.Qt3DExtras",
    "PySide6.QtMultimedia",
    "PySide6.QtMultimediaWidgets",
    "PySide6.QtCharts",
    "PySide6.QtDataVisualization",
    "PySide6.QtBluetooth",
    "PySide6.QtNfc",
    "PySide6.QtPositioning",
    "PySide6.QtLocation",
    "PySide6.QtSensors",
    "PySide6.QtSerialPort",
    "PySide6.QtSql",
    "PySide6.QtTest",
    "PySide6.QtPdf",
    "PySide6.QtPdfWidgets",
    "onnxruntime",
    "pymupdf4llm",
    "pymupdf_layout",
    "networkx",
    "matplotlib",
    "scipy",
    "tkinter",
    "pytest",
]


def build() -> int:
    ensure_app_icon(ICON_PATH)

    cmd = [
        sys.executable,
        "-m",
        "PyInstaller",
        "--noconfirm",
        "--clean",
        "--windowed",
        "--onefile",
        "--name",
        "Generador de Recibos de Sueldo",
        "--icon",
        str(ICON_PATH),
        "--add-data",
        f"{ICON_PATH};assets",
    ]

    for mod in EXCLUDED_MODULES:
        cmd.extend(["--exclude-module", mod])

    cmd.append(str(PROJECT_ROOT / "app.py"))

    print("Ejecutando PyInstaller...")
    print(" ".join(cmd))
    result = subprocess.run(cmd, cwd=str(PROJECT_ROOT))
    if result.returncode == 0:
        exe_path = PROJECT_ROOT / "dist" / "Generador de Recibos de Sueldo.exe"
        print(f"\n[OK] Ejecutable generado en:\n{exe_path}")
    return result.returncode


if __name__ == "__main__":
    raise SystemExit(build())
