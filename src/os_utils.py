"""Utilidades de sistema operativo para Windows (abrir PDF, carpetas, imprimir e ícono)."""

from __future__ import annotations

import os
import subprocess
from pathlib import Path
from PIL import Image, ImageDraw, ImageFont


def open_file_in_os(file_path: str | Path) -> None:
    """Abre un archivo (por ejemplo, PDF) con la aplicación predeterminada de Windows."""
    path = Path(file_path).resolve()
    if not path.exists():
        raise FileNotFoundError(f"El archivo no existe en disco:\n{path}")
    os.startfile(str(path))  # type: ignore[attr-defined]


def open_folder_in_explorer(path: str | Path, select_file: bool = False) -> None:
    """Abre una carpeta en el Explorador de Windows, opcionalmente seleccionando un archivo."""
    target = Path(path).resolve()
    if select_file and target.is_file():
        subprocess.Popen(["explorer", "/select,", str(target)])
        return

    folder = target if target.is_dir() else target.parent
    if not folder.exists():
        folder.mkdir(parents=True, exist_ok=True)
    os.startfile(str(folder))  # type: ignore[attr-defined]


def print_pdf_in_windows(file_path: str | Path) -> bool:
    """Envía un PDF a imprimir en Windows usando el verbo 'print'.

    Retorna True si el comando de impresión fue aceptado por el shell de Windows.
    Si el visor PDF predeterminado no registra el verbo 'print', lanza OSError.
    """
    path = Path(file_path).resolve()
    if not path.exists():
        raise FileNotFoundError(f"El archivo PDF no existe:\n{path}")
    os.startfile(str(path), "print")  # type: ignore[attr-defined]
    return True


def ensure_app_icon(icon_path: Path) -> Path:
    """Genera un ícono .ico profesional si no existe aún."""
    if icon_path.exists():
        return icon_path

    icon_path.parent.mkdir(parents=True, exist_ok=True)
    size = 256
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)

    # Fondo redondeado azul marino corporativo (#18324b)
    draw.rounded_rectangle(
        [(16, 16), (size - 16, size - 16)],
        radius=44,
        fill=(24, 50, 75, 255),
    )

    # Hoja de documento blanca centrada
    draw.rounded_rectangle(
        [(62, 46), (194, 210)],
        radius=14,
        fill=(255, 255, 255, 255),
    )

    # Barra superior del documento
    draw.rounded_rectangle(
        [(76, 62), (180, 82)],
        radius=5,
        fill=(24, 50, 75, 255),
    )

    # Líneas simulando tabla de recibo
    for y_pos, fill_col in (
        (98, (186, 203, 220, 255)),
        (118, (217, 226, 236, 255)),
        (138, (186, 203, 220, 255)),
        (158, (217, 226, 236, 255)),
    ):
        draw.rounded_rectangle([(76, y_pos), (180, y_pos + 11)], radius=3, fill=fill_col)

    # Banda destacada de total con acento verde/azul
    draw.rounded_rectangle(
        [(76, 180), (180, 198)],
        radius=4,
        fill=(37, 99, 235, 255),
    )

    # Pequeño signo "$" en la banda superior o esquina
    try:
        font = ImageFont.truetype("arialbd.ttf", 14)
    except Exception:
        font = ImageFont.load_default()
    draw.text((84, 64), "RECIBO", fill=(255, 255, 255, 255), font=font)

    img.save(
        str(icon_path),
        format="ICO",
        sizes=[(256, 256), (128, 128), (64, 64), (48, 48), (32, 32), (16, 16)],
    )
    return icon_path
