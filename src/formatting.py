"""Funciones de formato argentino ($ 1.234,56), horas y detección de período."""

from __future__ import annotations

import datetime
from decimal import Decimal, ROUND_HALF_UP
import re
import unicodedata
from typing import Tuple

from src.config import MONTH_NAME_TO_NUMBER, MONTHS_ES


def format_currency(value: float | int | None) -> str:
    """Formatea un importe en formato argentino: `$ 1.234,56` o `-$ 87,36`.

    Usa redondeo comercial ROUND_HALF_UP (igual que Excel) y evita `-0,00`.
    """
    if value is None:
        dec = Decimal("0.00")
    else:
        try:
            num = float(value)
            dec = Decimal(str(num)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        except Exception:
            dec = Decimal("0.00")

    if dec == Decimal("0.00"):
        dec = Decimal("0.00")

    negative = dec < 0
    abs_val = abs(dec)
    # Formato US con comas para miles y punto decimal, luego intercambiamos
    us_formatted = f"{abs_val:,.2f}"
    ar_formatted = us_formatted.replace(",", "_").replace(".", ",").replace("_", ".")
    if negative:
        return f"-$ {ar_formatted}"
    return f"$ {ar_formatted}"


def format_hours(value: float | int | None) -> str:
    """Formatea la cantidad de horas sin ceros decimales innecesarios.

    Ejemplos:
      0 -> "0"
      76.0 -> "76"
      7.5 -> "7,5"
      12.25 -> "12,25"
    """
    if value is None:
        return "0"
    try:
        num = float(value)
    except (TypeError, ValueError):
        return "0"

    if abs(num) < 1e-9:
        return "0"

    if abs(num - round(num)) < 1e-6:
        return str(int(round(num)))

    formatted = f"{num:.2f}".rstrip("0").rstrip(".")
    return formatted.replace(".", ",")


def normalize_text(text: str) -> str:
    """Normaliza texto en mayúsculas y sin tildes para comparaciones."""
    cleaned = unicodedata.normalize("NFKD", str(text or ""))
    without_accents = "".join(ch for ch in cleaned if not unicodedata.combining(ch))
    return re.sub(r"\s+", " ", without_accents).strip().upper()


def parse_period_year_month(
    period_text: str,
    fallback_text: str = "",
) -> Tuple[int, int, str, bool]:
    """Detecta (year, month_number, month_name, detected_ok) a partir del período.

    Soporta formatos como:
      - "2° QUINCENA Y MES NOVIEMBRE DE 2026"
      - "1.ª QUINCENA · NOVIEMBRE DE 2026"
      - "LIQUIDACIÓN 11/2026"
      - "OCTUBRE 2026"
    """
    combined_sources = [period_text or "", fallback_text or ""]
    year = None
    month_num = None

    for source in combined_sources:
        norm = normalize_text(source)
        if not norm:
            continue

        # 1. Buscar año de 4 dígitos (2000-2099)
        if year is None:
            year_match = re.search(r"\b(20\d{2})\b", norm)
            if year_match:
                year = int(year_match.group(1))

        # 2. Buscar nombre de mes en español
        if month_num is None:
            for name, num in sorted(
                MONTH_NAME_TO_NUMBER.items(), key=lambda x: len(x[0]), reverse=True
            ):
                if re.search(rf"\b{re.escape(name)}\b", norm):
                    month_num = num
                    break

        # 3. Buscar formato MM/YYYY o MM-YYYY (por ejemplo 11/2026)
        if month_num is None or year is None:
            mm_yyyy = re.search(r"\b(0?[1-9]|1[0-2])\s*[/\-]\s*(20\d{2})\b", norm)
            if mm_yyyy:
                if month_num is None:
                    month_num = int(mm_yyyy.group(1))
                if year is None:
                    year = int(mm_yyyy.group(2))

        if year is not None and month_num is not None:
            break

    detected_ok = year is not None and month_num is not None
    now = datetime.datetime.now()
    final_year = year if year is not None else now.year
    final_month = month_num if month_num is not None else now.month
    final_month_name = MONTHS_ES[final_month]
    return final_year, final_month, final_month_name, detected_ok


def sanitize_filename(name: str) -> str:
    """Elimina caracteres inválidos para nombres de archivo en Windows."""
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", (name or "").strip())
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" .")
    return cleaned or "RECIBOS_DE_SUELDO"


def build_default_pdf_filename(periodo_text: str, year: int, month_name: str) -> str:
    """Genera un nombre de archivo PDF descriptivo y limpio para el lote."""
    base = sanitize_filename(periodo_text)
    if not base or base == "RECIBOS_DE_SUELDO":
        base = f"{month_name}_{year}"
    return f"Recibos_de_Haberes - {base}.pdf"
