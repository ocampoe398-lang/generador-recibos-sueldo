"""Generador de recibos de sueldo en PDF con plantilla fija A4 vertical (ReportLab)."""

from __future__ import annotations

import io
from pathlib import Path
from typing import Callable, Optional

import pymupdf
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import (
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

from src.formatting import format_currency, format_hours
from src.models import EmployeeRecord, PayrollBatch

# Paleta corporativa fija idéntica al PDF de referencia
COLOR_NAVY = colors.HexColor("#18324b")
COLOR_SUBTITLE = colors.HexColor("#536273")
COLOR_BLACK = colors.HexColor("#000000")
COLOR_WHITE = colors.HexColor("#ffffff")
COLOR_ROW_ALT_1 = colors.HexColor("#f3f6f9")
COLOR_HEADER_ALT = colors.HexColor("#e6edf3")
COLOR_ROW_ALT_2 = colors.HexColor("#f7f9fb")
COLOR_TOTAL_BG = colors.HexColor("#e7eef5")
COLOR_GRID = colors.HexColor("#c9d2dc")
COLOR_TOTAL_BORDER = colors.HexColor("#aebdca")
COLOR_NOTE = colors.HexColor("#555555")

# Medidas fijas idénticas al PDF de referencia (A4 vertical: 210 x 297 mm)
MARGIN_LEFT = 16.5 * mm
MARGIN_RIGHT = 16.5 * mm
MARGIN_TOP = 15.0 * mm
MARGIN_BOTTOM = 15.0 * mm

# Ancho útil de tablas: 210 - 33 = 177 mm
TABLE1_COL_WIDTHS = [66 * mm, 35 * mm, 38 * mm, 38 * mm]
TABLE2_COL_WIDTHS = [119 * mm, 58 * mm]
TABLE3_COL_WIDTHS = [119 * mm, 58 * mm]

ProgressCallback = Callable[[int, int, str], None]


def _build_styles() -> dict[str, ParagraphStyle]:
    """Crea estilos tipográficos fijos para todos los recibos."""
    return {
        "title": ParagraphStyle(
            "ReciboTitle",
            fontName="Helvetica-Bold",
            fontSize=16,
            leading=20,
            alignment=TA_CENTER,
            textColor=COLOR_NAVY,
            spaceAfter=2 * mm,
        ),
        "subtitle": ParagraphStyle(
            "ReciboSubtitle",
            fontName="Helvetica",
            fontSize=9,
            leading=12,
            alignment=TA_CENTER,
            textColor=COLOR_SUBTITLE,
            spaceAfter=8 * mm,
        ),
        "employee": ParagraphStyle(
            "ReciboEmployee",
            fontName="Helvetica-Bold",
            fontSize=13,
            leading=16,
            alignment=TA_LEFT,
            textColor=COLOR_NAVY,
            leftIndent=1,
            spaceAfter=2.5 * mm,
        ),
        "note": ParagraphStyle(
            "ReciboNote",
            fontName="Helvetica",
            fontSize=7.5,
            leading=9.2,
            alignment=TA_LEFT,
            textColor=COLOR_NOTE,
            leftIndent=1,
            rightIndent=1,
        ),
    }


def _escape_xml(text: str) -> str:
    """Escapa caracteres especiales para ReportLab Paragraph."""
    return (
        str(text or "")
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
    )


def _build_employee_flowables(
    emp: EmployeeRecord,
    batch: PayrollBatch,
    styles: dict[str, ParagraphStyle],
) -> list:
    """Construye los elementos ReportLab para una página individual de recibo."""
    flowables = []

    # Encabezado fijo centrado
    flowables.append(Paragraph("RECIBO DE HABERES", styles["title"]))
    flowables.append(
        Paragraph(_escape_xml(batch.periodo_display.upper()), styles["subtitle"])
    )

    # Identificación del empleado
    emp_heading = f"Empleado: {_escape_xml(emp.display_title)}"
    flowables.append(Paragraph(emp_heading, styles["employee"]))

    # ------------------------------------------------------------------
    # TABLA 1: Horas trabajadas (siempre 4 filas fijas + encabezado)
    # ------------------------------------------------------------------
    horas_data = [
        ["Concepto", "Cantidad de horas", "Valor por hora", "Importe"],
        [
            "Horas normales",
            format_hours(emp.cant_hs_normal),
            format_currency(emp.valor_hs_normal),
            format_currency(emp.importe_hs_normal),
        ],
        [
            "Horas nocturnas",
            format_hours(emp.cant_hs_nocturna),
            format_currency(emp.valor_hs_nocturna),
            format_currency(emp.importe_hs_nocturna),
        ],
        [
            "Horas extras al 50%",
            format_hours(emp.cant_hs_extra_50),
            format_currency(emp.valor_hs_extra_50),
            format_currency(emp.importe_hs_extra_50),
        ],
        [
            "Horas extras al 100%",
            format_hours(emp.cant_hs_extra_100),
            format_currency(emp.valor_hs_extra_100),
            format_currency(emp.importe_hs_extra_100),
        ],
    ]

    table1 = Table(
        horas_data,
        colWidths=TABLE1_COL_WIDTHS,
        rowHeights=[9 * mm, 10 * mm, 10 * mm, 10 * mm, 10 * mm],
    )
    table1.setStyle(
        TableStyle(
            [
                # Encabezado azul marino
                ("BACKGROUND", (0, 0), (-1, 0), COLOR_NAVY),
                ("TEXTCOLOR", (0, 0), (-1, 0), COLOR_WHITE),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (-1, 0), 8.5),
                ("ALIGN", (0, 0), (0, 0), "LEFT"),
                ("ALIGN", (1, 0), (-1, 0), "CENTER"),
                # Filas de datos alternadas
                ("BACKGROUND", (0, 1), (-1, 1), COLOR_WHITE),
                ("BACKGROUND", (0, 2), (-1, 2), COLOR_ROW_ALT_1),
                ("BACKGROUND", (0, 3), (-1, 3), COLOR_WHITE),
                ("BACKGROUND", (0, 4), (-1, 4), COLOR_ROW_ALT_1),
                ("TEXTCOLOR", (0, 1), (-1, -1), COLOR_BLACK),
                ("FONTNAME", (0, 1), (-1, -1), "Helvetica"),
                ("FONTSIZE", (0, 1), (-1, -1), 8.5),
                ("ALIGN", (0, 1), (0, -1), "LEFT"),
                ("ALIGN", (1, 1), (-1, -1), "RIGHT"),
                # Alineación vertical y paddings
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 7),
                ("RIGHTPADDING", (0, 0), (-1, -1), 7),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                # Grilla sutil exacta
                ("GRID", (0, 0), (-1, -1), 0.4, COLOR_GRID),
            ]
        )
    )
    flowables.append(table1)
    flowables.append(Spacer(1, 5 * mm))

    # ------------------------------------------------------------------
    # TABLA 2: Otros conceptos y descuentos (siempre las 9 filas fijas)
    # ------------------------------------------------------------------
    otros_rows = [
        ["Otros conceptos", "Importe"],
        ["Bonificaciones y viáticos", format_currency(emp.bonificaciones_viaticos)],
        ["Premio de puntualidad", format_currency(emp.premio_puntualidad)],
        ["Premio de asistencia", format_currency(emp.premio_asistencia)],
        ["Adicional obra social / ajustes", format_currency(emp.adicional_obra_social)],
        ["Ajuste primera quincena", format_currency(emp.ajuste_primera_quincena)],
        ["Bono COVID-19", format_currency(emp.bono_covid)],
        ["Redondeo", format_currency(emp.redondeo)],
        ["DESC. DE VALE", format_currency(emp.desc_vale)],
        [
            "Otros descuentos informados en el archivo",
            format_currency(emp.otros_descuentos),
        ],
    ]

    table2_styles = [
        ("BACKGROUND", (0, 0), (-1, 0), COLOR_HEADER_ALT),
        ("TEXTCOLOR", (0, 0), (-1, 0), COLOR_BLACK),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, 0), 8.5),
        ("ALIGN", (0, 0), (1, 0), "LEFT"),
        ("TEXTCOLOR", (0, 1), (-1, -1), COLOR_BLACK),
        ("FONTNAME", (0, 1), (-1, -1), "Helvetica"),
        ("FONTSIZE", (0, 1), (-1, -1), 8.5),
        ("ALIGN", (0, 1), (0, -1), "LEFT"),
        ("ALIGN", (1, 1), (1, -1), "RIGHT"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 7),
        ("RIGHTPADDING", (0, 0), (-1, -1), 7),
        ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
        ("GRID", (0, 0), (-1, -1), 0.4, COLOR_GRID),
    ]
    for row_idx in range(1, len(otros_rows)):
        bg = COLOR_WHITE if row_idx % 2 == 1 else COLOR_ROW_ALT_2
        table2_styles.append(("BACKGROUND", (0, row_idx), (-1, row_idx), bg))

    table2 = Table(
        otros_rows,
        colWidths=TABLE2_COL_WIDTHS,
        rowHeights=[8 * mm] * len(otros_rows),
    )
    table2.setStyle(TableStyle(table2_styles))
    flowables.append(table2)
    flowables.append(Spacer(1, 5 * mm))

    # ------------------------------------------------------------------
    # TABLA 3: Totales (Subtotal informado + TOTAL A PAGAR)
    # ------------------------------------------------------------------
    totales_data = [
        ["Subtotal informado", format_currency(emp.subtotal)],
        ["TOTAL A PAGAR (según archivo)", format_currency(emp.total_a_pagar)],
    ]

    table3 = Table(
        totales_data,
        colWidths=TABLE3_COL_WIDTHS,
        rowHeights=[9 * mm, 12 * mm],
    )
    table3.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), COLOR_WHITE),
                ("TEXTCOLOR", (0, 0), (-1, 0), COLOR_BLACK),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica"),
                ("FONTSIZE", (0, 0), (-1, 0), 10),
                ("BACKGROUND", (0, 1), (-1, 1), COLOR_TOTAL_BG),
                ("TEXTCOLOR", (0, 1), (-1, 1), COLOR_NAVY),
                ("FONTNAME", (0, 1), (-1, 1), "Helvetica-Bold"),
                ("FONTSIZE", (0, 1), (-1, 1), 10),
                ("ALIGN", (0, 0), (0, -1), "LEFT"),
                ("ALIGN", (1, 0), (1, -1), "RIGHT"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 8),
                ("RIGHTPADDING", (0, 0), (-1, -1), 8),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                ("BOX", (0, 0), (-1, -1), 0.7, COLOR_TOTAL_BORDER),
                ("INNERGRID", (0, 0), (-1, -1), 0.4, COLOR_GRID),
            ]
        )
    )
    flowables.append(table3)
    flowables.append(Spacer(1, 3.5 * mm))

    # ------------------------------------------------------------------
    # Nota aclaratoria fija (sin espacios para firmas)
    # ------------------------------------------------------------------
    if batch.has_discount_columns:
        note_text = (
            "Nota: Los descuentos reflejan los importes informados en las columnas de descuentos "
            "del archivo fuente. Los valores de hora extra al 50% y al 100% se calcularon dividiendo "
            "el importe informado por la cantidad de horas; cuando la cantidad es cero, se muestra "
            "$ 0,00. Los importes originales de subtotal, bono, redondeo y total se conservan."
        )
    else:
        note_text = (
            "Nota: El archivo fuente no contiene una columna de descuentos ni registra descuentos "
            "individuales. Por eso se muestran los descuentos como $ 0,00. Los valores de hora extra "
            "al 50% y al 100% se calcularon dividiendo el importe informado por la cantidad de horas; "
            "cuando la cantidad es cero, se muestra $ 0,00. Los importes originales de subtotal, "
            "bono, redondeo y total se conservan."
        )
    flowables.append(Paragraph(note_text, styles["note"]))

    return flowables


class _ProgressDocTemplate(SimpleDocTemplate):
    """SimpleDocTemplate que reporta avance por cada página generada."""

    def __init__(
        self,
        filename: str | io.BytesIO,
        employees: list[EmployeeRecord],
        progress_callback: Optional[ProgressCallback] = None,
        **kwargs,
    ):
        super().__init__(filename, **kwargs)
        self._employees = employees
        self._progress_callback = progress_callback
        self._total = max(len(employees), 1)

    def afterPage(self) -> None:
        super().afterPage()
        if self._progress_callback is not None:
            page_num = self.page
            idx = min(page_num - 1, len(self._employees) - 1)
            emp_name = self._employees[idx].display_title if self._employees else ""
            self._progress_callback(min(page_num, self._total), self._total, emp_name)


def generate_payslips_pdf(
    batch: PayrollBatch,
    output_path: str | Path,
    progress_callback: Optional[ProgressCallback] = None,
) -> Path:
    """Genera un único PDF A4 vertical con un recibo por página para todos los empleados."""
    if not batch.employees:
        raise ValueError("No hay empleados cargados para generar recibos.")

    out = Path(output_path).resolve()
    out.parent.mkdir(parents=True, exist_ok=True)

    styles = _build_styles()
    story: list = []
    total = len(batch.employees)

    for idx, emp in enumerate(batch.employees):
        story.extend(_build_employee_flowables(emp, batch, styles))
        if idx < total - 1:
            story.append(PageBreak())

    doc = _ProgressDocTemplate(
        str(out),
        employees=batch.employees,
        progress_callback=progress_callback,
        pagesize=A4,
        leftMargin=MARGIN_LEFT,
        rightMargin=MARGIN_RIGHT,
        topMargin=MARGIN_TOP,
        bottomMargin=MARGIN_BOTTOM,
        title=f"Recibos de Haberes - {batch.periodo_display}",
        author="Generador de Recibos de Sueldo",
    )
    doc.build(story)
    return out


def generate_single_employee_pdf_bytes(
    batch: PayrollBatch,
    employee_index: int,
) -> bytes:
    """Genera en memoria un PDF de 1 página para la vista previa instantánea."""
    if not (0 <= employee_index < len(batch.employees)):
        raise IndexError("Índice de empleado fuera de rango.")

    emp = batch.employees[employee_index]
    styles = _build_styles()
    story = _build_employee_flowables(emp, batch, styles)

    buffer = io.BytesIO()
    doc = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        leftMargin=MARGIN_LEFT,
        rightMargin=MARGIN_RIGHT,
        topMargin=MARGIN_TOP,
        bottomMargin=MARGIN_BOTTOM,
        title=f"Vista Previa - {emp.display_title}",
    )
    doc.build(story)
    return buffer.getvalue()


def render_pdf_bytes_to_png(pdf_bytes: bytes, zoom: float = 1.5) -> bytes:
    """Renderiza la primera página de un PDF en memoria a PNG usando PyMuPDF."""
    doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    try:
        page = doc[0]
        matrix = pymupdf.Matrix(zoom, zoom)
        pix = page.get_pixmap(matrix=matrix, alpha=False)
        return pix.tobytes("png")
    finally:
        doc.close()


def render_pdf_file_page_to_png(
    pdf_path: str | Path,
    page_index: int = 0,
    zoom: float = 1.5,
) -> tuple[bytes, int]:
    """Renderiza una página de un PDF en disco a PNG y devuelve (png_bytes, total_pages)."""
    doc = pymupdf.open(str(pdf_path))
    try:
        total = len(doc)
        safe_idx = max(0, min(page_index, total - 1))
        page = doc[safe_idx]
        matrix = pymupdf.Matrix(zoom, zoom)
        pix = page.get_pixmap(matrix=matrix, alpha=False)
        return pix.tobytes("png"), total
    finally:
        doc.close()
