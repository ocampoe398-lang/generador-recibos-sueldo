"""Lectura, interpretación y validación de planillas Excel (.xlsx) con Pandas y OpenPyXL."""

from __future__ import annotations

import math
import re
from collections import Counter
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
import pandas as pd

from src.formatting import normalize_text, parse_period_year_month
from src.models import EmployeeRecord, PayrollBatch, ValidationIssue

# Índices de columnas fijos (0-based: A=0 .. T=19)
COL_EMPLEADO = 0
COL_VALOR_HS_NORMAL = 1
COL_CANT_HS_NORMAL = 2
COL_IMPORTE_HS_NORMAL = 3
COL_VALOR_HS_NOCTURNA = 4
COL_CANT_HS_NOCTURNA = 5
COL_IMPORTE_HS_NOCTURNA = 6
COL_BONIF_VIATICOS = 7
COL_PUNTUALIDAD = 8
COL_ASISTENCIA = 9
COL_CANT_EXTRA_50 = 10
COL_IMPORTE_EXTRA_50 = 11
COL_ADIC_OBRA_SOCIAL = 12
COL_CANT_EXTRA_100 = 13
COL_IMPORTE_EXTRA_100 = 14
COL_AJUSTE_1RA_QUINC = 15
COL_SUBTOTAL = 16
COL_BONO_COVID = 17
COL_REDONDEO = 18
COL_TOTAL_A_PAGAR = 19

EXPECTED_HEADER_KEYWORDS = (
    "EMPLEAD",
    "VALOR",
    "NORMAL",
    "NOCTURNA",
    "IMPORTE",
    "BONIF",
    "PUNTUALIDAD",
    "ASISTENCIA",
    "EXTRA",
    "SUBTOTAL",
    "COVID",
    "REDONDEO",
    "TOTAL",
)

SUMMARY_ROW_LABELS = {
    "TOTAL",
    "TOTALES",
    "TOTAL GENERAL",
    "SUBTOTAL",
    "SUBTOTALES",
    "SUMA",
    "SUMATORIA",
}

EXCEL_ERROR_TOKENS = {
    "#DIV/0!",
    "#VALUE!",
    "#REF!",
    "#NAME?",
    "#N/A",
    "#NUM!",
    "#NULL!",
}


def _parse_number(
    value: Any,
    row_number: int,
    field_label: str,
    employee_name: str,
    issues: List[ValidationIssue],
) -> float:
    """Convierte de forma segura un valor de celda a float respetando el valor original."""
    if value is None:
        return 0.0

    if isinstance(value, bool):
        return 0.0

    if isinstance(value, (int, float)):
        if math.isnan(value) or math.isinf(value):
            return 0.0
        return float(value)

    text = str(value).strip()
    if not text or text == "-":
        return 0.0

    upper = text.upper()
    if upper in EXCEL_ERROR_TOKENS:
        issues.append(
            ValidationIssue(
                severity="error",
                message=f"Error de fórmula Excel ({upper}) en '{field_label}' (fila {row_number}).",
                row_number=row_number,
                employee_name=employee_name,
            )
        )
        return 0.0

    # Limpiar símbolos monetarios y espacios
    cleaned = text.replace("$", "").replace("ARS", "").replace(" ", "")
    # Detectar formato argentino (1.234,56) vs inglés (1,234.56)
    if "," in cleaned and "." in cleaned:
        if cleaned.rfind(",") > cleaned.rfind("."):
            cleaned = cleaned.replace(".", "").replace(",", ".")
        else:
            cleaned = cleaned.replace(",", "")
    elif "," in cleaned:
        cleaned = cleaned.replace(",", ".")

    try:
        parsed = float(cleaned)
        if math.isnan(parsed) or math.isinf(parsed):
            return 0.0
        return parsed
    except ValueError:
        issues.append(
            ValidationIssue(
                severity="warning",
                message=(
                    f"Valor no numérico '{text}' en '{field_label}' (fila {row_number}); "
                    "se tomó como $ 0,00."
                ),
                row_number=row_number,
                employee_name=employee_name,
            )
        )
        return 0.0


def _select_best_sheet(workbook: openpyxl.Workbook) -> openpyxl.worksheet.worksheet.Worksheet:
    """Selecciona automáticamente la hoja de liquidación sin depender de su nombre."""
    best_sheet = None
    best_score = -1

    for sheet in workbook.worksheets:
        if sheet.max_row < 2 or sheet.max_column < 1:
            continue

        row2_values = [
            normalize_text(sheet.cell(row=2, column=col).value)
            for col in range(1, min(sheet.max_column, 30) + 1)
        ]
        joined = " ".join(v for v in row2_values if v)
        score = sum(1 for kw in EXPECTED_HEADER_KEYWORDS if kw in joined)

        if score > best_score:
            best_score = score
            best_sheet = sheet

    if best_sheet is not None:
        return best_sheet
    return workbook.worksheets[0]


def _detect_period_text(ws: openpyxl.worksheet.worksheet.Worksheet) -> str:
    """Detecta el período en la primera fila de la hoja."""
    for col in range(1, max(ws.max_column, 20) + 1):
        val = ws.cell(row=1, column=col).value
        if val is not None:
            text = str(val).strip()
            if text:
                return text
    return ""


def _detect_discount_columns(headers: List[str]) -> Tuple[List[int], List[Tuple[int, str]]]:
    """Identifica dinámicamente columnas de descuentos si existen en el archivo.

    Retorna:
      - vale_cols: índices de columnas correspondientes a DESC. DE VALE
      - other_discount_cols: lista de (índice, nombre_encabezado) de otros descuentos
    """
    vale_cols: List[int] = []
    other_discount_cols: List[Tuple[int, str]] = []

    for idx, raw_header in enumerate(headers):
        # Las columnas A..T (0..19) son fijas según especificación, salvo que en
        # versiones futuras se agreguen columnas a partir de U (idx >= 20).
        if idx < 20:
            continue

        norm = normalize_text(raw_header)
        if not norm:
            continue

        is_vale = "VALE" in norm and ("DESC" in norm or "DESCUENTO" in norm or norm == "VALE")
        is_other_discount = any(
            kw in norm
            for kw in (
                "DESC",
                "DESCUENTO",
                "ADELANTO",
                "RETENCION",
                "EMBARGO",
                "PRESTAMO",
                "DEDUCCION",
            )
        )

        if is_vale:
            vale_cols.append(idx)
        elif is_other_discount:
            other_discount_cols.append((idx, str(raw_header).strip()))

    return vale_cols, other_discount_cols


def _clean_employee_name(raw_value: Any) -> str:
    """Limpia espacios sobrantes al inicio/fin y espacios dobles del nombre."""
    if raw_value is None:
        return ""
    text = str(raw_value).strip()
    text = re.sub(r"\s{2,}", " ", text)
    return text


def process_excel_file(file_path: str | Path) -> PayrollBatch:
    """Procesa un archivo Excel (.xlsx) y devuelve un PayrollBatch validado."""
    path = Path(file_path).resolve()
    if not path.exists():
        raise FileNotFoundError(f"No se encontró el archivo: {path}")
    if path.suffix.lower() not in (".xlsx", ".xlsm"):
        raise ValueError("El archivo seleccionado debe tener formato Excel (.xlsx).")

    try:
        wb_values = openpyxl.load_workbook(path, data_only=True, read_only=False)
    except Exception as exc:
        raise ValueError(f"No se pudo abrir el archivo Excel: {exc}") from exc

    try:
        ws = _select_best_sheet(wb_values)
        sheet_name = ws.title
        max_col = max(ws.max_column, 20)

        # Fila 1: período
        periodo_raw = _detect_period_text(ws)

        # Fila 2: encabezados
        headers: List[str] = []
        for col in range(1, max_col + 1):
            val = ws.cell(row=2, column=col).value
            headers.append("" if val is None else str(val).strip())

        # Leer filas 3..N en un DataFrame de Pandas para procesamiento tabular limpio
        raw_rows: List[List[Any]] = []
        excel_row_numbers: List[int] = []
        for row_idx in range(3, ws.max_row + 1):
            row_vals = [ws.cell(row=row_idx, column=col).value for col in range(1, max_col + 1)]
            # Ignorar filas completamente vacías
            if all(v is None or (isinstance(v, str) and not v.strip()) for v in row_vals):
                continue
            raw_rows.append(row_vals)
            excel_row_numbers.append(row_idx)
    finally:
        wb_values.close()

    col_names = [f"col_{i}" for i in range(max_col)]
    df = pd.DataFrame(raw_rows, columns=col_names)
    df["_excel_row"] = excel_row_numbers

    batch_issues: List[ValidationIssue] = []

    # Validar encabezados mínimos esperados
    header_concat = normalize_text(" ".join(headers[:20]))
    matched_kw = sum(1 for kw in EXPECTED_HEADER_KEYWORDS if kw in header_concat)
    if matched_kw < 4:
        batch_issues.append(
            ValidationIssue(
                severity="warning",
                message=(
                    "Los encabezados de la fila 2 no coinciden completamente con la plantilla "
                    "esperada. Revise la vista previa antes de generar el PDF definitivo."
                ),
            )
        )

    # Detectar año y mes del período (con respaldo en encabezado P o nombre de archivo)
    header_p = headers[COL_AJUSTE_1RA_QUINC] if len(headers) > COL_AJUSTE_1RA_QUINC else ""
    fallback_hint = f"{header_p} {path.stem}"
    year, month_num, month_name, detected_ok = parse_period_year_month(
        periodo_raw, fallback_text=fallback_hint
    )

    if not periodo_raw:
        periodo_display = f"{month_name} DE {year}"
        batch_issues.append(
            ValidationIssue(
                severity="warning",
                message=(
                    "No se detectó texto de período en la primera fila del Excel. "
                    f"Se asignó '{periodo_display}' por defecto."
                ),
            )
        )
    else:
        periodo_display = periodo_raw
        if not detected_ok:
            batch_issues.append(
                ValidationIssue(
                    severity="warning",
                    message=(
                        f"No se pudo detectar automáticamente mes y año desde '{periodo_raw}'. "
                        f"Se sugiere carpeta {year}/{month_name}; puede ajustarla antes de generar."
                    ),
                )
            )

    # Detectar columnas de descuentos futuras si existen
    vale_cols, other_discount_cols = _detect_discount_columns(headers)
    detected_discount_names = [headers[i] for i in vale_cols] + [
        name for _, name in other_discount_cols
    ]
    has_discount_columns = bool(detected_discount_names)

    # Parsear registros de empleados
    employees: List[EmployeeRecord] = []

    for _, row in df.iterrows():
        row_num = int(row["_excel_row"])
        emp_name = _clean_employee_name(row.get(f"col_{COL_EMPLEADO}"))
        if not emp_name:
            # Ignorar filas separadoras vacías (aunque tengan 0 en columna T)
            continue

        if normalize_text(emp_name) in SUMMARY_ROW_LABELS:
            # Ignorar fila de totales generales si existiera
            continue

        row_issues: List[ValidationIssue] = []

        def get_num(col_idx: int, label: str) -> float:
            val = row.get(f"col_{col_idx}") if col_idx < max_col else None
            return _parse_number(val, row_num, label, emp_name, row_issues)

        # Horas normales (B, C, D)
        valor_hs_normal = get_num(COL_VALOR_HS_NORMAL, "Valor hora normal")
        cant_hs_normal = get_num(COL_CANT_HS_NORMAL, "Cantidad horas normales")
        importe_hs_normal = get_num(COL_IMPORTE_HS_NORMAL, "Importe horas normales")

        # Horas nocturnas (E, F, G)
        valor_hs_nocturna = get_num(COL_VALOR_HS_NOCTURNA, "Valor hora nocturna")
        cant_hs_nocturna = get_num(COL_CANT_HS_NOCTURNA, "Cantidad horas nocturnas")
        importe_hs_nocturna = get_num(COL_IMPORTE_HS_NOCTURNA, "Importe horas nocturnas")

        # Horas extras 50% (K, L)
        cant_extra_50 = get_num(COL_CANT_EXTRA_50, "Cantidad horas extras al 50%")
        importe_extra_50 = get_num(COL_IMPORTE_EXTRA_50, "Importe horas extras al 50%")
        if cant_extra_50 > 0:
            valor_extra_50 = importe_extra_50 / cant_extra_50
        else:
            valor_extra_50 = 0.0
            if abs(importe_extra_50) > 1e-6:
                row_issues.append(
                    ValidationIssue(
                        severity="warning",
                        message=(
                            "Tiene importe en horas extras al 50% pero la cantidad de horas es 0 "
                            f"(fila {row_num})."
                        ),
                        row_number=row_num,
                        employee_name=emp_name,
                    )
                )

        # Horas extras 100% (N, O)
        cant_extra_100 = get_num(COL_CANT_EXTRA_100, "Cantidad horas extras al 100%")
        importe_extra_100 = get_num(COL_IMPORTE_EXTRA_100, "Importe horas extras al 100%")
        if cant_extra_100 > 0:
            valor_extra_100 = importe_extra_100 / cant_extra_100
        else:
            valor_extra_100 = 0.0
            if abs(importe_extra_100) > 1e-6:
                row_issues.append(
                    ValidationIssue(
                        severity="warning",
                        message=(
                            "Tiene importe en horas extras al 100% pero la cantidad de horas es 0 "
                            f"(fila {row_num})."
                        ),
                        row_number=row_num,
                        employee_name=emp_name,
                    )
                )

        # Otros conceptos (H, I, J, M, P, R, S)
        bonif_viaticos = get_num(COL_BONIF_VIATICOS, "Bonificaciones y viáticos")
        puntualidad = get_num(COL_PUNTUALIDAD, "Premio de puntualidad")
        asistencia = get_num(COL_ASISTENCIA, "Premio de asistencia")
        adic_obra_social = get_num(COL_ADIC_OBRA_SOCIAL, "Adicional obra social / ajustes")
        ajuste_1ra_quinc = get_num(COL_AJUSTE_1RA_QUINC, "Ajuste primera quincena")
        bono_covid = get_num(COL_BONO_COVID, "Bono COVID-19")
        redondeo = get_num(COL_REDONDEO, "Redondeo")

        # Totales originales del Excel (Q, T) — nunca modificarlos
        subtotal = get_num(COL_SUBTOTAL, "Subtotal")
        total_a_pagar = get_num(COL_TOTAL_A_PAGAR, "Total a pagar")

        # Descuentos (si existen en columnas adicionales; si no, 0.0)
        desc_vale = 0.0
        for v_idx in vale_cols:
            desc_vale += get_num(v_idx, headers[v_idx] or "DESC. DE VALE")

        otros_descuentos = 0.0
        detalle_otros_desc: Dict[str, float] = {}
        for d_idx, d_name in other_discount_cols:
            val_d = get_num(d_idx, d_name)
            otros_descuentos += val_d
            detalle_otros_desc[d_name] = val_d

        # Validaciones útiles para la revisión previa
        if total_a_pagar <= 0:
            row_issues.append(
                ValidationIssue(
                    severity="warning",
                    message=(
                        f"El 'Total a pagar' es menor o igual a $ 0,00 (fila {row_num}). "
                        "Verifique que el archivo Excel haya guardado los valores calculados."
                    ),
                    row_number=row_num,
                    employee_name=emp_name,
                )
            )

        if cant_hs_normal > 0 and abs(importe_hs_normal) < 1e-6:
            row_issues.append(
                ValidationIssue(
                    severity="warning",
                    message=f"Horas normales > 0 pero su importe es $ 0,00 (fila {row_num}).",
                    row_number=row_num,
                    employee_name=emp_name,
                )
            )

        if cant_hs_nocturna > 0 and abs(importe_hs_nocturna) < 1e-6:
            row_issues.append(
                ValidationIssue(
                    severity="warning",
                    message=f"Horas nocturnas > 0 pero su importe es $ 0,00 (fila {row_num}).",
                    row_number=row_num,
                    employee_name=emp_name,
                )
            )

        employees.append(
            EmployeeRecord(
                row_number=row_num,
                empleado=emp_name,
                valor_hs_normal=valor_hs_normal,
                cant_hs_normal=cant_hs_normal,
                importe_hs_normal=importe_hs_normal,
                valor_hs_nocturna=valor_hs_nocturna,
                cant_hs_nocturna=cant_hs_nocturna,
                importe_hs_nocturna=importe_hs_nocturna,
                cant_hs_extra_50=cant_extra_50,
                valor_hs_extra_50=valor_extra_50,
                importe_hs_extra_50=importe_extra_50,
                cant_hs_extra_100=cant_extra_100,
                valor_hs_extra_100=valor_extra_100,
                importe_hs_extra_100=importe_extra_100,
                bonificaciones_viaticos=bonif_viaticos,
                premio_puntualidad=puntualidad,
                premio_asistencia=asistencia,
                adicional_obra_social=adic_obra_social,
                ajuste_primera_quincena=ajuste_1ra_quinc,
                bono_covid=bono_covid,
                redondeo=redondeo,
                desc_vale=desc_vale,
                otros_descuentos=otros_descuentos,
                detalle_otros_descuentos=detalle_otros_desc,
                subtotal=subtotal,
                total_a_pagar=total_a_pagar,
                issues=row_issues,
            )
        )

    # Identificar empleados con múltiples registros (ej. "Ibañez, Gonzalo — registro 1 de 2")
    name_counts = Counter(normalize_text(e.empleado) for e in employees)
    running_index: Dict[str, int] = {}
    for emp in employees:
        key = normalize_text(emp.empleado)
        total_occ = name_counts[key]
        if total_occ > 1:
            running_index[key] = running_index.get(key, 0) + 1
            emp.occurrence_index = running_index[key]
            emp.occurrence_total = total_occ
            emp.issues.append(
                ValidationIssue(
                    severity="info",
                    message=(
                        f"Empleado con múltiples registros en la planilla "
                        f"(registro {emp.occurrence_index} de {emp.occurrence_total}, fila {emp.row_number})."
                    ),
                    row_number=emp.row_number,
                    employee_name=emp.empleado,
                )
            )

    if not employees:
        batch_issues.append(
            ValidationIssue(
                severity="error",
                message=(
                    "No se detectaron registros de empleados válidos a partir de la fila 3. "
                    "Verifique la estructura del archivo Excel."
                ),
            )
        )

    return PayrollBatch(
        source_file_path=str(path),
        source_file_name=path.name,
        sheet_name=sheet_name,
        periodo_raw=periodo_raw,
        periodo_display=periodo_display,
        year=year,
        month_number=month_num,
        month_name=month_name,
        has_discount_columns=has_discount_columns,
        detected_discount_columns=detected_discount_names,
        employees=employees,
        issues=batch_issues,
    )
