"""Ventana principal de la aplicación Generador de Recibos de Sueldo."""

from __future__ import annotations

from pathlib import Path
from typing import Optional

from PySide6.QtCore import Qt, QThread, Signal
from PySide6.QtGui import QColor, QDragEnterEvent, QDropEvent, QIcon
from PySide6.QtWidgets import (
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from src.config import APP_NAME, APP_VERSION, get_resource_dir
from src.excel_processor import process_excel_file
from src.formatting import format_currency, format_hours
from src.history_manager import HistoryManager
from src.models import PayrollBatch
from src.os_utils import ensure_app_icon, open_file_in_os, open_folder_in_explorer
from src.pdf_generator import generate_payslips_pdf
from src.ui.history_widget import HistoryWidget
from src.ui.preview_dialog import PreviewDialog


class PdfGenerationWorker(QThread):
    """Hilo en segundo plano para generar el PDF definitivo sin bloquear la interfaz."""

    progress_changed = Signal(int, int, str)
    finished_ok = Signal(str)
    failed = Signal(str)

    def __init__(self, batch: PayrollBatch, output_path: Path):
        super().__init__()
        self.batch = batch
        self.output_path = output_path

    def run(self) -> None:
        try:
            def on_progress(current: int, total: int, emp_name: str) -> None:
                self.progress_changed.emit(current, total, emp_name)

            out = generate_payslips_pdf(
                self.batch,
                self.output_path,
                progress_callback=on_progress,
            )
            self.finished_ok.emit(str(out))
        except Exception as exc:
            self.failed.emit(str(exc))


class MainWindow(QMainWindow):
    """Ventana principal: Generador de Recibos de Sueldo + Historial de Recibos."""

    def __init__(self):
        super().__init__()
        self.history_manager = HistoryManager()
        self.selected_excel_path: Optional[Path] = None
        self.current_batch: Optional[PayrollBatch] = None
        self.last_generated_pdf: Optional[Path] = None
        self._worker: Optional[PdfGenerationWorker] = None
        self._pending_year: int = 0
        self._pending_month: int = 0
        self._displayed_indices: list[int] = []

        self.setWindowTitle(APP_NAME)
        self.resize(1240, 820)
        self.setMinimumSize(1000, 680)
        self.setAcceptDrops(True)

        icon_path = ensure_app_icon(get_resource_dir() / "assets" / "app_icon.ico")
        if icon_path.exists():
            self.setWindowIcon(QIcon(str(icon_path)))

        self._build_ui()

    def _build_ui(self) -> None:
        central = QWidget()
        self.setCentralWidget(central)
        main_layout = QVBoxLayout(central)
        main_layout.setContentsMargins(0, 0, 0, 0)
        main_layout.setSpacing(0)

        # ------------------------------------------------------------------
        # Encabezado superior corporativo
        # ------------------------------------------------------------------
        header = QFrame()
        header.setObjectName("AppHeader")
        header.setFixedHeight(74)
        header_layout = QHBoxLayout(header)
        header_layout.setContentsMargins(24, 10, 24, 10)

        title_block = QVBoxLayout()
        title_block.setSpacing(2)
        lbl_title = QLabel(APP_NAME)
        lbl_title.setObjectName("AppTitle")
        lbl_sub = QLabel(
            "Automatización local de recibos de haberes desde Excel (.xlsx) a PDF A4 — 100% offline"
        )
        lbl_sub.setObjectName("AppSubtitle")
        title_block.addWidget(lbl_title)
        title_block.addWidget(lbl_sub)
        header_layout.addLayout(title_block, 1)

        lbl_ver = QLabel(f"v{APP_VERSION}")
        lbl_ver.setStyleSheet(
            "color: #cbd5e1; background-color: #23476b; padding: 4px 10px; "
            "border-radius: 10px; font-size: 11px; font-weight: 600;"
        )
        header_layout.addWidget(lbl_ver)
        main_layout.addWidget(header)

        # ------------------------------------------------------------------
        # Pestañas principales: Generador | Historial de Recibos
        # ------------------------------------------------------------------
        tabs_wrapper = QWidget()
        tabs_layout = QVBoxLayout(tabs_wrapper)
        tabs_layout.setContentsMargins(16, 12, 16, 12)
        tabs_layout.setSpacing(0)

        self.tabs = QTabWidget()
        self.generator_tab = self._build_generator_tab()
        self.history_widget = HistoryWidget(self.history_manager)

        self.tabs.addTab(self.generator_tab, "Generador de Recibos")
        self.tabs.addTab(self.history_widget, "HISTORIAL DE RECIBOS")
        self.tabs.currentChanged.connect(self._on_tab_changed)

        tabs_layout.addWidget(self.tabs)
        main_layout.addWidget(tabs_wrapper, 1)

    def _build_generator_tab(self) -> QWidget:
        tab = QWidget()
        layout = QVBoxLayout(tab)
        layout.setContentsMargins(12, 14, 12, 10)
        layout.setSpacing(12)

        # ------------------------------------------------------------------
        # Paso 1 y 2: Carga y procesamiento del Excel
        # ------------------------------------------------------------------
        upload_card = QFrame()
        upload_card.setProperty("card", True)
        upload_layout = QHBoxLayout(upload_card)
        upload_layout.setContentsMargins(18, 16, 18, 16)
        upload_layout.setSpacing(16)

        self.btn_load_excel = QPushButton("CARGAR ARCHIVO EXCEL")
        self.btn_load_excel.setProperty("variant", "hero")
        self.btn_load_excel.setMinimumWidth(240)
        self.btn_load_excel.setMinimumHeight(48)
        self.btn_load_excel.clicked.connect(self._on_load_excel)
        upload_layout.addWidget(self.btn_load_excel)

        file_info_col = QVBoxLayout()
        file_info_col.setSpacing(4)
        self.lbl_file_name = QLabel("Ningún archivo seleccionado")
        self.lbl_file_name.setStyleSheet(
            "font-size: 14px; font-weight: 700; color: #18324b;"
        )
        self.lbl_file_detail = QLabel(
            "Seleccione una planilla .xlsx (o arrástrela sobre esta ventana) y luego presione PROCESAR PLANILLA."
        )
        self.lbl_file_detail.setProperty("muted", True)
        self.lbl_file_detail.setWordWrap(True)
        file_info_col.addWidget(self.lbl_file_name)
        file_info_col.addWidget(self.lbl_file_detail)
        upload_layout.addLayout(file_info_col, 1)

        self.lbl_file_badge = QLabel("Sin cargar")
        self.lbl_file_badge.setProperty("badge", "neutral")
        self.lbl_file_badge.setFixedHeight(28)
        upload_layout.addWidget(self.lbl_file_badge, 0, Qt.AlignmentFlag.AlignVCenter)

        self.btn_process = QPushButton("PROCESAR PLANILLA")
        self.btn_process.setProperty("variant", "primary")
        self.btn_process.setMinimumWidth(190)
        self.btn_process.setMinimumHeight(44)
        self.btn_process.setEnabled(False)
        self.btn_process.clicked.connect(self._on_process_excel)
        upload_layout.addWidget(self.btn_process)

        layout.addWidget(upload_card)

        # ------------------------------------------------------------------
        # Indicadores resumen (Empleados detectados, Período, Total, Alertas)
        # ------------------------------------------------------------------
        kpi_row = QHBoxLayout()
        kpi_row.setSpacing(12)

        self.kpi_employees_val = self._create_kpi_card(
            kpi_row, "Empleados / registros detectados", "0"
        )
        self.kpi_period_val = self._create_kpi_card(
            kpi_row, "Período detectado", "—"
        )
        self.kpi_total_val = self._create_kpi_card(
            kpi_row, "Total general a pagar", "$ 0,00"
        )
        self.kpi_alerts_val = self._create_kpi_card(
            kpi_row, "Estado / verificaciones", "En espera"
        )
        layout.addLayout(kpi_row)

        # ------------------------------------------------------------------
        # Vista previa de los datos procesados
        # ------------------------------------------------------------------
        preview_card = QFrame()
        preview_card.setProperty("card", True)
        preview_layout = QVBoxLayout(preview_card)
        preview_layout.setContentsMargins(16, 12, 16, 14)
        preview_layout.setSpacing(10)

        table_header = QHBoxLayout()
        lbl_prev_title = QLabel("Vista previa de los datos procesados")
        lbl_prev_title.setProperty("sectionTitle", True)
        table_header.addWidget(lbl_prev_title)

        lbl_hint = QLabel("(Doble clic en un empleado para revisar su recibo en PDF)")
        lbl_hint.setProperty("muted", True)
        table_header.addWidget(lbl_hint)
        table_header.addStretch(1)

        self.table_filter = QLineEdit()
        self.table_filter.setPlaceholderText("Buscar empleado en la planilla...")
        self.table_filter.setFixedWidth(260)
        self.table_filter.textChanged.connect(self._refresh_preview_table)
        table_header.addWidget(self.table_filter)
        preview_layout.addLayout(table_header)

        self.data_table = QTableWidget(0, 10)
        self.data_table.setHorizontalHeaderLabels(
            [
                "Fila",
                "Empleado",
                "Hs. Normales",
                "Imp. Normal",
                "Hs. Noct.",
                "Imp. Noct.",
                "Extras 50% / 100%",
                "Otros conceptos",
                "Subtotal",
                "TOTAL A PAGAR",
            ]
        )
        self.data_table.setAlternatingRowColors(True)
        self.data_table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.data_table.setSelectionMode(QTableWidget.SelectionMode.SingleSelection)
        self.data_table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.data_table.verticalHeader().setVisible(False)
        self.data_table.cellDoubleClicked.connect(self._on_table_double_clicked)

        hdr = self.data_table.horizontalHeader()
        hdr.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        hdr.setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        for col in range(2, 10):
            hdr.setSectionResizeMode(col, QHeaderView.ResizeMode.ResizeToContents)

        preview_layout.addWidget(self.data_table, 1)
        layout.addWidget(preview_card, 1)

        # ------------------------------------------------------------------
        # Sección inferior: Generar PDF, barra de progreso y abrir carpeta
        # ------------------------------------------------------------------
        action_card = QFrame()
        action_card.setProperty("card", True)
        action_layout = QVBoxLayout(action_card)
        action_layout.setContentsMargins(16, 12, 16, 14)
        action_layout.setSpacing(10)

        progress_row = QHBoxLayout()
        progress_row.setSpacing(12)
        self.lbl_progress_status = QLabel("Cargue una planilla Excel para comenzar.")
        self.lbl_progress_status.setProperty("muted", True)
        progress_row.addWidget(self.lbl_progress_status, 1)

        self.progress_bar = QProgressBar()
        self.progress_bar.setRange(0, 100)
        self.progress_bar.setValue(0)
        self.progress_bar.setFixedWidth(340)
        progress_row.addWidget(self.progress_bar)
        action_layout.addLayout(progress_row)

        buttons_row = QHBoxLayout()
        buttons_row.setSpacing(12)

        self.btn_open_folder = QPushButton("ABRIR CARPETA DE RECIBOS")
        self.btn_open_folder.setMinimumHeight(42)
        self.btn_open_folder.clicked.connect(self._on_open_recibos_folder)
        buttons_row.addWidget(self.btn_open_folder)

        self.btn_open_last_pdf = QPushButton("Abrir último PDF generado")
        self.btn_open_last_pdf.setMinimumHeight(42)
        self.btn_open_last_pdf.setEnabled(False)
        self.btn_open_last_pdf.clicked.connect(self._on_open_last_pdf)
        buttons_row.addWidget(self.btn_open_last_pdf)

        buttons_row.addStretch(1)

        self.btn_generate_pdf = QPushButton("GENERAR RECIBOS PDF")
        self.btn_generate_pdf.setProperty("variant", "success")
        self.btn_generate_pdf.setMinimumWidth(250)
        self.btn_generate_pdf.setMinimumHeight(44)
        self.btn_generate_pdf.setEnabled(False)
        self.btn_generate_pdf.clicked.connect(lambda: self._open_review_and_generate(0))
        buttons_row.addWidget(self.btn_generate_pdf)

        action_layout.addLayout(buttons_row)
        layout.addWidget(action_card)

        return tab

    @staticmethod
    def _create_kpi_card(parent_layout: QHBoxLayout, label_text: str, initial_val: str) -> QLabel:
        card = QFrame()
        card.setProperty("kpi", True)
        vbox = QVBoxLayout(card)
        vbox.setContentsMargins(14, 10, 14, 10)
        vbox.setSpacing(3)

        lbl = QLabel(label_text)
        lbl.setProperty("kpiLabel", True)
        val = QLabel(initial_val)
        val.setProperty("kpiValue", True)
        val.setWordWrap(True)

        vbox.addWidget(lbl)
        vbox.addWidget(val)
        parent_layout.addWidget(card, 1)
        return val

    # ------------------------------------------------------------------
    # Soporte de arrastrar y soltar archivos Excel (.xlsx)
    # ------------------------------------------------------------------
    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        if event.mimeData().hasUrls():
            for url in event.mimeData().urls():
                if url.toLocalFile().lower().endswith((".xlsx", ".xlsm")):
                    event.acceptProposedAction()
                    return
        event.ignore()

    def dropEvent(self, event: QDropEvent) -> None:
        for url in event.mimeData().urls():
            local_file = url.toLocalFile()
            if local_file.lower().endswith((".xlsx", ".xlsm")):
                self._set_selected_excel(Path(local_file))
                self.tabs.setCurrentIndex(0)
                return

    # ------------------------------------------------------------------
    # Flujo principal: Cargar -> Procesar -> Revisar -> Generar PDF
    # ------------------------------------------------------------------
    def _on_load_excel(self) -> None:
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "Seleccionar planilla Excel de sueldos",
            "",
            "Planillas Excel (*.xlsx *.xlsm);;Todos los archivos (*.*)",
        )
        if file_path:
            self._set_selected_excel(Path(file_path))

    def _set_selected_excel(self, path: Path) -> None:
        self.selected_excel_path = path
        self.current_batch = None
        self.data_table.setRowCount(0)
        self.table_filter.clear()
        self.progress_bar.setValue(0)

        self.lbl_file_name.setText(path.name)
        self.lbl_file_detail.setText(f"Ubicación: {path}")
        self._set_badge(self.lbl_file_badge, "Listo para procesar", "warn")

        self.kpi_employees_val.setText("0")
        self.kpi_period_val.setText("Pendiente de procesar")
        self.kpi_total_val.setText("$ 0,00")
        self.kpi_alerts_val.setText("Presione PROCESAR PLANILLA")

        self.btn_process.setEnabled(True)
        self.btn_generate_pdf.setEnabled(False)
        self.lbl_progress_status.setText(
            f"Archivo '{path.name}' cargado. Presione PROCESAR PLANILLA para analizar los registros."
        )

    def _on_process_excel(self) -> None:
        if not self.selected_excel_path:
            QMessageBox.information(
                self, "Archivo requerido", "Primero seleccione un archivo Excel (.xlsx)."
            )
            return

        try:
            batch = process_excel_file(self.selected_excel_path)
        except Exception as exc:
            self._set_badge(self.lbl_file_badge, "Error al leer", "error")
            QMessageBox.critical(
                self,
                "Error al procesar la planilla",
                f"No se pudo interpretar el archivo Excel:\n\n{exc}",
            )
            return

        self.current_batch = batch
        self.progress_bar.setValue(0)

        # Actualizar indicadores KPI
        self.kpi_employees_val.setText(str(batch.employee_count))
        self.kpi_period_val.setText(batch.periodo_display)
        self.kpi_total_val.setText(format_currency(batch.total_general))

        all_issues = batch.all_issues
        err_cnt = sum(1 for i in all_issues if i.severity == "error")
        warn_cnt = sum(1 for i in all_issues if i.severity == "warning")
        info_cnt = sum(1 for i in all_issues if i.severity == "info")

        if err_cnt > 0:
            self.kpi_alerts_val.setText(f"{err_cnt} error(es), {warn_cnt} adv.")
            self._set_badge(self.lbl_file_badge, "Procesado con errores", "error")
        elif warn_cnt > 0:
            self.kpi_alerts_val.setText(f"{warn_cnt} advertencia(s)")
            self._set_badge(self.lbl_file_badge, "Procesado con advertencias", "warn")
        elif info_cnt > 0:
            self.kpi_alerts_val.setText(f"OK ({info_cnt} aviso/s)")
            self._set_badge(self.lbl_file_badge, "Planilla procesada", "ok")
        else:
            self.kpi_alerts_val.setText("Sin observaciones")
            self._set_badge(self.lbl_file_badge, "Planilla procesada", "ok")

        discount_note = (
            f" · Descuentos detectados: {', '.join(batch.detected_discount_columns)}"
            if batch.has_discount_columns
            else " · Sin columnas de descuentos ($ 0,00)"
        )
        self.lbl_file_detail.setText(
            f"Hoja leída: '{batch.sheet_name}' · Carpeta sugerida: RECIBOS/{batch.year}/{batch.month_name}/{discount_note}"
        )

        self._refresh_preview_table()
        can_generate = batch.employee_count > 0
        self.btn_generate_pdf.setEnabled(can_generate)

        if can_generate:
            self.lbl_progress_status.setText(
                f"Se detectaron {batch.employee_count} registros válidos. "
                "Presione GENERAR RECIBOS PDF para revisar la vista previa y confirmar."
            )
        else:
            self.lbl_progress_status.setText(
                "No se encontraron registros de empleados válidos a partir de la fila 3."
            )
            QMessageBox.warning(
                self,
                "Sin registros detectados",
                "No se detectaron empleados válidos a partir de la fila 3 del archivo Excel.",
            )

    def _refresh_preview_table(self) -> None:
        self.data_table.setRowCount(0)
        self._displayed_indices = []
        if not self.current_batch:
            return

        query = self.table_filter.text().strip().lower()
        matching = [
            (idx, emp)
            for idx, emp in enumerate(self.current_batch.employees)
            if not query or query in emp.display_title.lower()
        ]

        self.data_table.setRowCount(len(matching))
        for row_idx, (real_idx, emp) in enumerate(matching):
            self._displayed_indices.append(real_idx)
            extras_total = emp.importe_hs_extra_50 + emp.importe_hs_extra_100
            otros_total = (
                emp.bonificaciones_viaticos
                + emp.premio_puntualidad
                + emp.premio_asistencia
                + emp.adicional_obra_social
                + emp.ajuste_primera_quincena
                + emp.bono_covid
                + emp.redondeo
            )

            prefix = "⚠ " if emp.has_warnings else ""
            row_values = [
                str(emp.row_number),
                f"{prefix}{emp.display_title}",
                format_hours(emp.cant_hs_normal),
                format_currency(emp.importe_hs_normal),
                format_hours(emp.cant_hs_nocturna),
                format_currency(emp.importe_hs_nocturna),
                format_currency(extras_total),
                format_currency(otros_total),
                format_currency(emp.subtotal),
                format_currency(emp.total_a_pagar),
            ]
            for col_idx, text in enumerate(row_values):
                item = QTableWidgetItem(text)
                if col_idx == 0 or col_idx >= 2:
                    item.setTextAlignment(
                        Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter
                    )
                if col_idx == 9:
                    font = item.font()
                    font.setBold(True)
                    item.setFont(font)
                    item.setForeground(QColor("#18324b"))
                if emp.has_warnings and col_idx == 1:
                    item.setForeground(QColor("#92400e"))
                self.data_table.setItem(row_idx, col_idx, item)

    def _on_table_double_clicked(self, row: int, _col: int) -> None:
        if 0 <= row < len(self._displayed_indices):
            self._open_review_and_generate(self._displayed_indices[row])

    def _open_review_and_generate(self, initial_index: int = 0) -> None:
        if not self.current_batch or not self.current_batch.employees:
            return

        dialog = PreviewDialog(
            batch=self.current_batch,
            history_manager=self.history_manager,
            initial_index=initial_index,
            parent=self,
        )
        dialog.exec()

        if dialog.reload_excel_requested:
            self._on_load_excel()
            return

        if not dialog.confirmed_generate or dialog.resolved_output_path is None:
            self.lbl_progress_status.setText(
                "Generación cancelada por el usuario. Puede revisar los datos o cargar otro Excel."
            )
            return

        # Iniciar generación real en segundo plano con barra de progreso
        self._pending_year = dialog.selected_year
        self._pending_month = dialog.selected_month
        self._start_pdf_generation(dialog.resolved_output_path)

    def _start_pdf_generation(self, output_path: Path) -> None:
        assert self.current_batch is not None
        self._set_controls_busy(True)
        self.progress_bar.setRange(0, self.current_batch.employee_count)
        self.progress_bar.setValue(0)
        self.lbl_progress_status.setText("Generando archivo PDF definitivo...")

        self._worker = PdfGenerationWorker(self.current_batch, output_path)
        self._worker.progress_changed.connect(self._on_generation_progress)
        self._worker.finished_ok.connect(self._on_generation_finished)
        self._worker.failed.connect(self._on_generation_failed)
        self._worker.start()

    def _on_generation_progress(self, current: int, total: int, emp_name: str) -> None:
        self.progress_bar.setRange(0, max(total, 1))
        self.progress_bar.setValue(current)
        self.lbl_progress_status.setText(
            f"Generando recibo {current} de {total}: {emp_name}"
        )

    def _on_generation_finished(self, pdf_path_str: str) -> None:
        self._set_controls_busy(False)
        pdf_path = Path(pdf_path_str)
        self.last_generated_pdf = pdf_path
        self.btn_open_last_pdf.setEnabled(True)

        if self.current_batch is not None:
            self.history_manager.record_generation(
                batch=self.current_batch,
                pdf_path=pdf_path,
                year=self._pending_year,
                month_number=self._pending_month,
            )
            self.history_widget.refresh_history()
            self.progress_bar.setValue(self.current_batch.employee_count)

        self.lbl_progress_status.setText(
            f"PDF definitivo generado y guardado en: {pdf_path}"
        )

        msg = QMessageBox(self)
        msg.setWindowTitle("Recibos generados correctamente")
        msg.setIcon(QMessageBox.Icon.Information)
        msg.setText("¡Los recibos de sueldo fueron generados con éxito!")
        msg.setInformativeText(
            f"Archivo guardado en:\n{pdf_path}\n\n"
            f"Se registró automáticamente en el HISTORIAL DE RECIBOS."
        )
        btn_open_pdf = msg.addButton("Abrir PDF ahora", QMessageBox.ButtonRole.AcceptRole)
        btn_open_dir = msg.addButton("Abrir carpeta", QMessageBox.ButtonRole.ActionRole)
        msg.addButton("Cerrar", QMessageBox.ButtonRole.RejectRole)
        msg.exec()

        if msg.clickedButton() == btn_open_pdf:
            open_file_in_os(pdf_path)
        elif msg.clickedButton() == btn_open_dir:
            open_folder_in_explorer(pdf_path, select_file=True)

    def _on_generation_failed(self, error_msg: str) -> None:
        self._set_controls_busy(False)
        self.progress_bar.setValue(0)
        self.lbl_progress_status.setText("Ocurrió un error al generar el PDF.")
        QMessageBox.critical(
            self,
            "Error al generar el PDF",
            f"No se pudo completar la generación del archivo PDF:\n\n{error_msg}",
        )

    def _set_controls_busy(self, busy: bool) -> None:
        self.btn_load_excel.setEnabled(not busy)
        self.btn_process.setEnabled(not busy and self.selected_excel_path is not None)
        self.btn_generate_pdf.setEnabled(
            not busy and self.current_batch is not None and self.current_batch.employee_count > 0
        )

    def _on_open_recibos_folder(self) -> None:
        if self.last_generated_pdf and self.last_generated_pdf.exists():
            open_folder_in_explorer(self.last_generated_pdf, select_file=True)
        elif self.current_batch is not None:
            folder = self.history_manager.get_period_folder(
                self.current_batch.year, self.current_batch.month_number
            )
            open_folder_in_explorer(folder)
        else:
            open_folder_in_explorer(self.history_manager.recibos_root)

    def _on_open_last_pdf(self) -> None:
        if self.last_generated_pdf and self.last_generated_pdf.exists():
            open_file_in_os(self.last_generated_pdf)
        else:
            QMessageBox.information(
                self, "Sin archivo", "Todavía no se ha generado ningún PDF en esta sesión."
            )

    def _on_tab_changed(self, index: int) -> None:
        if index == 1:
            self.history_widget.refresh_history()

    @staticmethod
    def _set_badge(label: QLabel, text: str, variant: str) -> None:
        label.setText(text)
        label.setProperty("badge", variant)
        label.style().unpolish(label)
        label.style().polish(label)
