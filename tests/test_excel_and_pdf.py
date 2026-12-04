"""Pruebas automatizadas (con datos 100% ficticios) de procesamiento Excel, PDF, historial e interfaz."""

from __future__ import annotations

import csv
import io
import os
import sys
import tempfile
from pathlib import Path

import openpyxl
import pymupdf

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from src.excel_processor import process_excel_file
from src.formatting import format_currency
from src.history_manager import HistoryManager
from src.pdf_generator import (
    generate_payslips_pdf,
    generate_single_employee_pdf_bytes,
    render_pdf_bytes_to_png,
)

# Planilla ficticia de ejemplo para pruebas unitarias (sin datos reales)
DEMO_EXCEL_CSV = """2° QUINCENA Y MES NOVIEMBRE DE 2026,,,,,,,,,,,,,,,,,,,
EMPLEADOS,VALOR HS. NORMAL,CANT.,IMPORTE,VALOR HS. NOCTURNA,,IMPORTE,BONIF.Y VIATICOS,Puntualidad,Asistencia,CANT.,HS.EXTRAS AL 50%,ADIC OBRA SOCIAL / AJUSTES,CANT.,HS.EXTRAS AL 100%,AJUSTE 1° QUINC 11/2026,SUBTOTAL,BONO COVID-19,REDONDEO,TOTAL A PAGAR
"Perez, Juan",10000.0,10,100000.0,11500.0,,0,,,,2,30000.0,,4,80000.0,,210000.0,,,210000.0
"Perez, Juan",10000.0,20,200000.0,11500.0,,0,,15000.0,30000.0,1,15000.0,,2,40000.0,5000.0,305000.0,2000,-87.36,306912.64
"Gomez, Maria",,,,,,,850000.0,,,10,150000.0,,5,100000.0,,1100000.0,4000,0,1104000.0
"Lopez, Carlos",,,,,,,620000.0,,,,0,18500.0,,0,,638500.0,4000,50.0,642550.0
"""


def build_sample_xlsx(target_path: Path, sheet_name: str = "Planilla_Demo_Nov") -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_name

    reader = csv.reader(io.StringIO(DEMO_EXCEL_CSV.strip()))
    for r_idx, row in enumerate(reader, start=1):
        for c_idx, cell_val in enumerate(row, start=1):
            if cell_val == "":
                ws.cell(row=r_idx, column=c_idx, value=None)
            else:
                try:
                    ws.cell(row=r_idx, column=c_idx, value=float(cell_val))
                except ValueError:
                    ws.cell(row=r_idx, column=c_idx, value=cell_val)

    target_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(target_path))
    return target_path


def test_excel_and_pdf_pipeline() -> None:
    with tempfile.TemporaryDirectory() as tmpdir:
        tmp = Path(tmpdir)
        sample_xlsx = build_sample_xlsx(tmp / "demo_noviembre_2026.xlsx")

        batch = process_excel_file(sample_xlsx)

        # 1. Período, año, mes y conteo de empleados ficticios
        assert batch.sheet_name == "Planilla_Demo_Nov"
        assert batch.periodo_display == "2° QUINCENA Y MES NOVIEMBRE DE 2026"
        assert batch.year == 2026
        assert batch.month_number == 11
        assert batch.month_name == "NOVIEMBRE"
        assert batch.employee_count == 4
        assert not batch.has_discount_columns

        # 2. Control de empleado duplicado (1 de 2 y 2 de 2) y redondeo negativo
        emp0, emp1 = batch.employees[0], batch.employees[1]
        assert emp0.display_title == "Perez, Juan — registro 1 de 2"
        assert emp1.display_title == "Perez, Juan — registro 2 de 2"
        assert abs(emp0.valor_hs_extra_50 - 15000.0) < 1e-6
        assert abs(emp0.valor_hs_extra_100 - 20000.0) < 1e-6
        assert format_currency(emp1.redondeo) == "-$ 87,36"

        # 3. Protección contra división por cero en horas extras = 0
        emp3 = batch.employees[3]
        assert emp3.cant_hs_extra_50 == 0.0
        assert emp3.valor_hs_extra_50 == 0.0
        assert emp3.desc_vale == 0.0

        # 4. Generación de PDF A4 + historial SQLite + protección contra sobrescritura
        history = HistoryManager(db_path=tmp / "test.db", recibos_root=tmp / "RECIBOS")
        target_pdf = history.build_target_pdf_path(batch.periodo_display, batch.year, batch.month_number)
        generated = generate_payslips_pdf(batch, target_pdf)
        assert generated.exists()

        doc = pymupdf.open(str(generated))
        try:
            assert len(doc) == 4
            p0 = doc[0]
            assert abs(p0.rect.width - 595.28) < 1.0
            assert abs(p0.rect.height - 841.89) < 1.0
            txt0 = p0.get_text()
            assert "RECIBO DE HABERES" in txt0
            assert "Perez, Juan — registro 1 de 2" in txt0
        finally:
            doc.close()

        # 5. Renderizado de vista previa PNG en memoria
        single_bytes = generate_single_employee_pdf_bytes(batch, 1)
        png_bytes = render_pdf_bytes_to_png(single_bytes, zoom=1.2)
        assert png_bytes.startswith(b"\x89PNG")

        # 6. Historial SQLite y versionado automático (_v2.pdf)
        entry = history.record_generation(batch, generated, batch.year, batch.month_number)
        assert entry.id is not None
        assert len(history.list_entries(year=2026, month_number=11)) == 1
        assert history.build_non_overwriting_path(generated).name.endswith("_v2.pdf")

        # 7. Soporte dinámico de columnas de descuentos
        wb_disc = openpyxl.load_workbook(str(sample_xlsx))
        ws_disc = wb_disc.active
        ws_disc.cell(row=2, column=21, value="DESC. DE VALE")
        ws_disc.cell(row=2, column=22, value="DESCUENTO ADELANTO")
        ws_disc.cell(row=3, column=21, value=15000.0)
        ws_disc.cell(row=3, column=22, value=5500.5)
        disc_xlsx = tmp / "con_descuentos.xlsx"
        wb_disc.save(str(disc_xlsx))

        batch_disc = process_excel_file(disc_xlsx)
        assert batch_disc.has_discount_columns is True
        assert abs(batch_disc.employees[0].desc_vale - 15000.0) < 1e-6
        assert abs(batch_disc.employees[0].otros_descuentos - 5500.5) < 1e-6

    print("[OK] Todas las pruebas sanitizadas de Excel, PDF, descuentos e historial pasaron!")


def test_qt_ui_smoke() -> None:
    """Smoke test de los componentes PySide6 en modo offscreen."""
    os.environ["QT_QPA_PLATFORM"] = "offscreen"
    from PySide6.QtWidgets import QApplication
    from src.ui.main_window import MainWindow
    from src.ui.preview_dialog import PreviewDialog

    with tempfile.TemporaryDirectory() as tmpdir:
        sample_xlsx = build_sample_xlsx(Path(tmpdir) / "demo_ui.xlsx")
        app = QApplication.instance() or QApplication([])
        win = MainWindow()
        win._set_selected_excel(sample_xlsx)
        win._on_process_excel()
        assert win.current_batch is not None
        assert win.current_batch.employee_count == 4

        dlg = PreviewDialog(win.current_batch, win.history_manager, initial_index=1, parent=win)
        assert dlg.employee_list.count() == 4
        assert dlg.pdf_image_label.pixmap() is not None
        dlg.close()
        win.close()
        app.processEvents()
    print("[OK] Smoke test de interfaz PySide6 pasó!")


if __name__ == "__main__":
    test_excel_and_pdf_pipeline()
    test_qt_ui_smoke()
