"""Pantalla de Revisión y Vista Previa antes de generar el PDF definitivo."""

from __future__ import annotations

from pathlib import Path
from typing import Optional

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor, QImage, QKeySequence, QPixmap, QShortcut
from PySide6.QtWidgets import (
    QComboBox,
    QDialog,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QSpinBox,
    QSplitter,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from src.config import MONTHS_ES, get_temp_preview_dir
from src.formatting import format_currency, format_hours, sanitize_filename
from src.history_manager import HistoryManager
from src.models import EmployeeRecord, PayrollBatch
from src.os_utils import open_file_in_os
from src.pdf_generator import (
    generate_payslips_pdf,
    generate_single_employee_pdf_bytes,
    render_pdf_bytes_to_png,
    render_pdf_file_page_to_png,
)


class PreviewDialog(QDialog):
    """Ventana obligatoria de revisión y confirmación antes de generar el PDF final."""

    def __init__(
        self,
        batch: PayrollBatch,
        history_manager: HistoryManager,
        initial_index: int = 0,
        parent: Optional[QWidget] = None,
    ):
        super().__init__(parent)
        self.batch = batch
        self.history_manager = history_manager
        self.current_index = max(0, min(initial_index, max(len(batch.employees) - 1, 0)))
        self.zoom_factor = 1.12

        # Resultado de la decisión del usuario
        self.confirmed_generate: bool = False
        self.reload_excel_requested: bool = False
        self.selected_year: int = batch.year
        self.selected_month: int = batch.month_number
        self.resolved_output_path: Optional[Path] = None

        self._filtered_indices: list[int] = list(range(len(batch.employees)))

        self.setWindowTitle("Vista Previa y Revisión de Recibos — Confirmar Generación")
        self.resize(1260, 820)
        self.setMinimumSize(1020, 680)
        self.setModal(True)

        self._build_ui()
        self._populate_employee_list()
        self._setup_shortcuts()
        self._select_employee_by_real_index(self.current_index)
        self._update_destination_preview()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(16, 14, 16, 14)
        root.setSpacing(12)

        # ------------------------------------------------------------------
        # Encabezado de revisión
        # ------------------------------------------------------------------
        header_card = QFrame()
        header_card.setProperty("card", True)
        header_layout = QHBoxLayout(header_card)
        header_layout.setContentsMargins(16, 12, 16, 12)

        title_col = QVBoxLayout()
        title_lbl = QLabel("REVISIÓN PREVIA DE RECIBOS")
        title_lbl.setProperty("sectionTitle", True)
        sub_lbl = QLabel(
            f"Período: {self.batch.periodo_display}   |   "
            f"Archivo origen: {self.batch.source_file_name}   |   "
            f"Empleados detectados: {self.batch.employee_count}   |   "
            f"Total general: {format_currency(self.batch.total_general)}"
        )
        sub_lbl.setProperty("muted", True)
        sub_lbl.setWordWrap(True)
        title_col.addWidget(title_lbl)
        title_col.addWidget(sub_lbl)
        header_layout.addLayout(title_col, 1)

        # Indicador rápido de alertas
        issues = self.batch.all_issues
        err_count = sum(1 for i in issues if i.severity == "error")
        warn_count = sum(1 for i in issues if i.severity == "warning")
        info_count = sum(1 for i in issues if i.severity == "info")

        badge = QLabel()
        if err_count > 0:
            badge.setText(f"⚠ {err_count} error(es), {warn_count} advertencia(s)")
            badge.setProperty("badge", "error")
        elif warn_count > 0:
            badge.setText(f"⚠ {warn_count} advertencia(s) · {info_count} aviso(s)")
            badge.setProperty("badge", "warn")
        elif info_count > 0:
            badge.setText(f"ℹ {info_count} aviso(s) informativo(s)")
            badge.setProperty("badge", "neutral")
        else:
            badge.setText("✓ Sin errores ni advertencias")
            badge.setProperty("badge", "ok")
        badge.setFixedHeight(28)
        header_layout.addWidget(badge, 0, Qt.AlignmentFlag.AlignVCenter)

        root.addWidget(header_card)

        # ------------------------------------------------------------------
        # Cuerpo principal dividido (Lista izquierda | Preview + Detalles derecha)
        # ------------------------------------------------------------------
        splitter = QSplitter(Qt.Orientation.Horizontal)
        splitter.setHandleWidth(6)

        # Panel izquierdo: lista de empleados + alertas globales
        left_panel = QFrame()
        left_panel.setProperty("card", True)
        left_layout = QVBoxLayout(left_panel)
        left_layout.setContentsMargins(12, 12, 12, 12)
        left_layout.setSpacing(8)

        left_title = QLabel(f"Empleados detectados ({self.batch.employee_count})")
        left_title.setProperty("sectionTitle", True)
        left_layout.addWidget(left_title)

        self.search_input = QLineEdit()
        self.search_input.setPlaceholderText("Filtrar empleado por nombre...")
        self.search_input.textChanged.connect(self._on_filter_changed)
        left_layout.addWidget(self.search_input)

        self.employee_list = QListWidget()
        self.employee_list.currentRowChanged.connect(self._on_list_row_changed)
        left_layout.addWidget(self.employee_list, 3)

        # Botones de navegación rápida
        nav_row = QHBoxLayout()
        self.btn_prev = QPushButton("◀ Anterior")
        self.btn_prev.clicked.connect(self._go_prev)
        self.lbl_counter = QLabel("1 / 1")
        self.lbl_counter.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.lbl_counter.setStyleSheet("font-weight: 700; color: #18324b;")
        self.btn_next = QPushButton("Siguiente ▶")
        self.btn_next.clicked.connect(self._go_next)
        nav_row.addWidget(self.btn_prev)
        nav_row.addWidget(self.lbl_counter, 1)
        nav_row.addWidget(self.btn_next)
        left_layout.addLayout(nav_row)

        # Panel compacto de alertas detectadas
        issues_lbl = QLabel(f"Alertas y verificaciones ({len(issues)})")
        issues_lbl.setProperty("sectionTitle", True)
        left_layout.addWidget(issues_lbl)

        self.issues_list = QListWidget()
        self.issues_list.setMaximumHeight(165)
        if not issues:
            item = QListWidgetItem("✓ No se detectaron errores ni datos faltantes.")
            item.setForeground(QColor("#166534"))
            self.issues_list.addItem(item)
        else:
            for issue in issues:
                prefix = {
                    "error": "[ERROR]",
                    "warning": "[ADVERTENCIA]",
                    "info": "[AVISO]",
                }.get(issue.severity, "[INFO]")
                emp_prefix = f"{issue.employee_name}: " if issue.employee_name else ""
                item = QListWidgetItem(f"{prefix} {emp_prefix}{issue.message}")
                if issue.severity == "error":
                    item.setForeground(QColor("#991b1b"))
                elif issue.severity == "warning":
                    item.setForeground(QColor("#92400e"))
                else:
                    item.setForeground(QColor("#334e68"))
                self.issues_list.addItem(item)
        left_layout.addWidget(self.issues_list, 1)

        splitter.addWidget(left_panel)

        # Panel derecho: Tabs con Vista Previa PDF en vivo + Detalle numérico
        right_panel = QFrame()
        right_panel.setProperty("card", True)
        right_layout = QVBoxLayout(right_panel)
        right_layout.setContentsMargins(12, 12, 12, 12)
        right_layout.setSpacing(8)

        # Barra superior del empleado actual + controles PDF
        emp_bar = QHBoxLayout()
        self.lbl_current_emp = QLabel("Empleado:")
        self.lbl_current_emp.setStyleSheet(
            "font-size: 15px; font-weight: 700; color: #18324b;"
        )
        emp_bar.addWidget(self.lbl_current_emp, 1)

        self.btn_zoom_out = QPushButton("−")
        self.btn_zoom_out.setFixedWidth(34)
        self.btn_zoom_out.setToolTip("Alejar vista previa")
        self.btn_zoom_out.clicked.connect(lambda: self._change_zoom(-0.2))

        self.btn_zoom_reset = QPushButton("100%")
        self.btn_zoom_reset.setFixedWidth(64)
        self.btn_zoom_reset.setToolTip("Restablecer zoom")
        self.btn_zoom_reset.clicked.connect(self._reset_zoom)

        self.btn_zoom_in = QPushButton("+")
        self.btn_zoom_in.setFixedWidth(34)
        self.btn_zoom_in.setToolTip("Acercar vista previa")
        self.btn_zoom_in.clicked.connect(lambda: self._change_zoom(0.2))

        self.btn_open_pdf_single = QPushButton("Abrir este recibo en PDF")
        self.btn_open_pdf_single.clicked.connect(self._open_single_preview_pdf)

        self.btn_open_pdf_all = QPushButton("Abrir vista previa completa (PDF)")
        self.btn_open_pdf_all.clicked.connect(self._open_full_preview_pdf)

        emp_bar.addWidget(self.btn_zoom_out)
        emp_bar.addWidget(self.btn_zoom_reset)
        emp_bar.addWidget(self.btn_zoom_in)
        emp_bar.addSpacing(8)
        emp_bar.addWidget(self.btn_open_pdf_single)
        emp_bar.addWidget(self.btn_open_pdf_all)
        right_layout.addLayout(emp_bar)

        self.right_tabs = QTabWidget()

        # Tab 1: Vista previa visual del recibo A4
        pdf_tab = QWidget()
        pdf_tab_layout = QVBoxLayout(pdf_tab)
        pdf_tab_layout.setContentsMargins(0, 6, 0, 0)

        self.pdf_scroll = QScrollArea()
        self.pdf_scroll.setObjectName("PdfPreviewScroll")
        self.pdf_scroll.setWidgetResizable(True)
        self.pdf_scroll.setAlignment(Qt.AlignmentFlag.AlignCenter)

        self.pdf_image_label = QLabel("Generando vista previa...")
        self.pdf_image_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.pdf_image_label.setStyleSheet("padding: 16px; background-color: transparent;")
        self.pdf_scroll.setWidget(self.pdf_image_label)
        pdf_tab_layout.addWidget(self.pdf_scroll)

        self.right_tabs.addTab(pdf_tab, "Vista Previa del Recibo (A4)")

        # Tab 2: Detalle tabular de importes del empleado seleccionado
        detail_tab = QWidget()
        detail_layout = QVBoxLayout(detail_tab)
        detail_layout.setContentsMargins(0, 8, 0, 0)

        self.detail_table = QTableWidget(0, 4)
        self.detail_table.setHorizontalHeaderLabels(
            ["Concepto", "Cantidad", "Valor por hora", "Importe"]
        )
        self.detail_table.setAlternatingRowColors(True)
        self.detail_table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.detail_table.verticalHeader().setVisible(False)
        self.detail_table.horizontalHeader().setSectionResizeMode(
            0, QHeaderView.ResizeMode.Stretch
        )
        for col in (1, 2, 3):
            self.detail_table.horizontalHeader().setSectionResizeMode(
                col, QHeaderView.ResizeMode.ResizeToContents
            )
        detail_layout.addWidget(self.detail_table)
        self.right_tabs.addTab(detail_tab, "Detalle de Importes del Empleado")

        right_layout.addWidget(self.right_tabs, 1)
        splitter.addWidget(right_panel)

        splitter.setSizes([360, 860])
        root.addWidget(splitter, 1)

        # ------------------------------------------------------------------
        # Barra de carpeta destino (RECIBOS/<AÑO>/<MES>/) y acciones finales
        # ------------------------------------------------------------------
        footer_card = QFrame()
        footer_card.setProperty("card", True)
        footer_layout = QVBoxLayout(footer_card)
        footer_layout.setContentsMargins(14, 10, 14, 12)
        footer_layout.setSpacing(10)

        # Fila de organización automática por año y mes
        dest_row = QHBoxLayout()
        dest_row.setSpacing(10)

        lbl_org = QLabel("Organización automática:")
        lbl_org.setStyleSheet("font-weight: 700; color: #18324b;")
        dest_row.addWidget(lbl_org)

        dest_row.addWidget(QLabel("Año:"))
        self.spin_year = QSpinBox()
        self.spin_year.setRange(2020, 2100)
        self.spin_year.setValue(self.batch.year)
        self.spin_year.setFixedWidth(82)
        self.spin_year.valueChanged.connect(self._update_destination_preview)
        dest_row.addWidget(self.spin_year)

        dest_row.addWidget(QLabel("Mes:"))
        self.combo_month = QComboBox()
        for num in range(1, 13):
            self.combo_month.addItem(MONTHS_ES[num], num)
        self.combo_month.setCurrentIndex(max(0, self.batch.month_number - 1))
        self.combo_month.setFixedWidth(135)
        self.combo_month.currentIndexChanged.connect(self._update_destination_preview)
        dest_row.addWidget(self.combo_month)

        self.lbl_dest_path = QLabel("")
        self.lbl_dest_path.setProperty("muted", True)
        self.lbl_dest_path.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        dest_row.addWidget(self.lbl_dest_path, 1)

        footer_layout.addLayout(dest_row)

        # Fila de botones de acción obligatorios
        actions_row = QHBoxLayout()
        actions_row.setSpacing(10)

        self.btn_reload_excel = QPushButton("Volver a cargar otro Excel")
        self.btn_reload_excel.clicked.connect(self._on_reload_excel)
        actions_row.addWidget(self.btn_reload_excel)

        actions_row.addStretch(1)

        self.btn_cancel = QPushButton("CANCELAR Y VOLVER A REVISAR")
        self.btn_cancel.setProperty("variant", "dangerOutline")
        self.btn_cancel.clicked.connect(self.reject)
        actions_row.addWidget(self.btn_cancel)

        self.btn_confirm = QPushButton("GENERAR PDF DEFINITIVO")
        self.btn_confirm.setProperty("variant", "success")
        self.btn_confirm.clicked.connect(self._on_confirm_generate)
        actions_row.addWidget(self.btn_confirm)

        footer_layout.addLayout(actions_row)
        root.addWidget(footer_card)

    def _setup_shortcuts(self) -> None:
        QShortcut(QKeySequence(Qt.Key.Key_Left), self, self._go_prev)
        QShortcut(QKeySequence(Qt.Key.Key_Right), self, self._go_next)

    def _populate_employee_list(self, filter_text: str = "") -> None:
        query = filter_text.strip().lower()
        self.employee_list.blockSignals(True)
        self.employee_list.clear()
        self._filtered_indices = []

        for idx, emp in enumerate(self.batch.employees):
            if query and query not in emp.display_title.lower():
                continue
            self._filtered_indices.append(idx)
            prefix = "⚠ " if emp.has_warnings else ""
            label = (
                f"{idx + 1}. {prefix}{emp.display_title}\n"
                f"    Total: {format_currency(emp.total_a_pagar)}"
            )
            item = QListWidgetItem(label)
            item.setData(Qt.ItemDataRole.UserRole, idx)
            if emp.has_warnings:
                item.setForeground(QColor("#92400e"))
            self.employee_list.addItem(item)

        self.employee_list.blockSignals(False)

        if self._filtered_indices:
            if self.current_index in self._filtered_indices:
                pos = self._filtered_indices.index(self.current_index)
            else:
                pos = 0
                self.current_index = self._filtered_indices[0]
            self.employee_list.setCurrentRow(pos)
            self._render_current_employee()

    def _on_filter_changed(self, text: str) -> None:
        self._populate_employee_list(text)

    def _select_employee_by_real_index(self, real_index: int) -> None:
        if real_index in self._filtered_indices:
            pos = self._filtered_indices.index(real_index)
            self.employee_list.setCurrentRow(pos)
        elif self._filtered_indices:
            self.employee_list.setCurrentRow(0)

    def _on_list_row_changed(self, row: int) -> None:
        if 0 <= row < len(self._filtered_indices):
            self.current_index = self._filtered_indices[row]
            self._render_current_employee()

    def _go_prev(self) -> None:
        cur_row = self.employee_list.currentRow()
        if cur_row > 0:
            self.employee_list.setCurrentRow(cur_row - 1)

    def _go_next(self) -> None:
        cur_row = self.employee_list.currentRow()
        if 0 <= cur_row < self.employee_list.count() - 1:
            self.employee_list.setCurrentRow(cur_row + 1)

    def _change_zoom(self, delta: float) -> None:
        self.zoom_factor = max(0.70, min(2.4, round(self.zoom_factor + delta, 2)))
        self.btn_zoom_reset.setText(f"{int(round(self.zoom_factor / 1.12 * 100))}%")
        self._render_current_employee()

    def _reset_zoom(self) -> None:
        self.zoom_factor = 1.12
        self.btn_zoom_reset.setText("100%")
        self._render_current_employee()

    def _render_current_employee(self) -> None:
        if not self.batch.employees:
            return
        emp = self.batch.employees[self.current_index]
        total = len(self.batch.employees)

        self.lbl_current_emp.setText(f"Empleado: {emp.display_title}  (Fila Excel {emp.row_number})")
        self.lbl_counter.setText(f"{self.current_index + 1} / {total}")

        cur_row = self.employee_list.currentRow()
        self.btn_prev.setEnabled(cur_row > 0)
        self.btn_next.setEnabled(0 <= cur_row < self.employee_list.count() - 1)

        # Renderizar recibo A4 en memoria y mostrarlo como imagen nítida
        try:
            pdf_bytes = generate_single_employee_pdf_bytes(self.batch, self.current_index)
            png_bytes = render_pdf_bytes_to_png(pdf_bytes, zoom=self.zoom_factor)
            qimg = QImage.fromData(png_bytes, "PNG")
            pixmap = QPixmap.fromImage(qimg)
            self.pdf_image_label.setPixmap(pixmap)
            self.pdf_image_label.setFixedSize(pixmap.size())
        except Exception as exc:
            self.pdf_image_label.setText(f"No se pudo renderizar la vista previa:\n{exc}")

        self._populate_detail_table(emp)

    def _populate_detail_table(self, emp: EmployeeRecord) -> None:
        rows = [
            ("Horas normales", format_hours(emp.cant_hs_normal), format_currency(emp.valor_hs_normal), format_currency(emp.importe_hs_normal)),
            ("Horas nocturnas", format_hours(emp.cant_hs_nocturna), format_currency(emp.valor_hs_nocturna), format_currency(emp.importe_hs_nocturna)),
            ("Horas extras al 50%", format_hours(emp.cant_hs_extra_50), format_currency(emp.valor_hs_extra_50), format_currency(emp.importe_hs_extra_50)),
            ("Horas extras al 100%", format_hours(emp.cant_hs_extra_100), format_currency(emp.valor_hs_extra_100), format_currency(emp.importe_hs_extra_100)),
            ("Bonificaciones y viáticos", "—", "—", format_currency(emp.bonificaciones_viaticos)),
            ("Premio de puntualidad", "—", "—", format_currency(emp.premio_puntualidad)),
            ("Premio de asistencia", "—", "—", format_currency(emp.premio_asistencia)),
            ("Adicional obra social / ajustes", "—", "—", format_currency(emp.adicional_obra_social)),
            ("Ajuste primera quincena", "—", "—", format_currency(emp.ajuste_primera_quincena)),
            ("Bono COVID-19", "—", "—", format_currency(emp.bono_covid)),
            ("Redondeo", "—", "—", format_currency(emp.redondeo)),
            ("DESC. DE VALE", "—", "—", format_currency(emp.desc_vale)),
            ("Otros descuentos informados en el archivo", "—", "—", format_currency(emp.otros_descuentos)),
            ("Subtotal informado", "—", "—", format_currency(emp.subtotal)),
            ("TOTAL A PAGAR (según archivo)", "—", "—", format_currency(emp.total_a_pagar)),
        ]
        self.detail_table.setRowCount(len(rows))
        for r_idx, row_data in enumerate(rows):
            is_total = r_idx == len(rows) - 1
            for c_idx, val in enumerate(row_data):
                item = QTableWidgetItem(val)
                if c_idx > 0:
                    item.setTextAlignment(
                        Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter
                    )
                if is_total:
                    font = item.font()
                    font.setBold(True)
                    item.setFont(font)
                    item.setBackground(QColor("#e7eef5"))
                    item.setForeground(QColor("#18324b"))
                self.detail_table.setItem(r_idx, c_idx, item)

    def _update_destination_preview(self) -> None:
        year = self.spin_year.value()
        month_num = self.combo_month.currentData() or 1
        target = self.history_manager.build_target_pdf_path(
            self.batch.periodo_display, year, month_num
        )
        exists_tag = "  (Ya existe: se pedirá confirmación)" if target.exists() else ""
        self.lbl_dest_path.setText(f"Destino: {target}{exists_tag}")

    def _open_single_preview_pdf(self) -> None:
        try:
            emp = self.batch.employees[self.current_index]
            pdf_bytes = generate_single_employee_pdf_bytes(self.batch, self.current_index)
            temp_dir = get_temp_preview_dir()
            safe_name = sanitize_filename(emp.display_title)
            temp_pdf = temp_dir / f"VISTA_PREVIA_{safe_name}.pdf"
            temp_pdf.write_bytes(pdf_bytes)
            open_file_in_os(temp_pdf)
        except Exception as exc:
            QMessageBox.warning(
                self,
                "Vista previa PDF",
                f"No se pudo abrir la vista previa PDF externa:\n{exc}",
            )

    def _open_full_preview_pdf(self) -> None:
        try:
            temp_dir = get_temp_preview_dir()
            temp_pdf = temp_dir / "VISTA_PREVIA_LOTE_COMPLETO.pdf"
            generate_payslips_pdf(self.batch, temp_pdf)
            open_file_in_os(temp_pdf)
        except Exception as exc:
            QMessageBox.warning(
                self,
                "Vista previa PDF completa",
                f"No se pudo generar o abrir la vista previa completa:\n{exc}",
            )

    def _on_reload_excel(self) -> None:
        self.reload_excel_requested = True
        self.confirmed_generate = False
        self.reject()

    def _on_confirm_generate(self) -> None:
        year = self.spin_year.value()
        month_num = self.combo_month.currentData() or 1
        target_path = self.history_manager.build_target_pdf_path(
            self.batch.periodo_display, year, month_num
        )

        # Protección obligatoria contra sobrescritura sin confirmación
        if target_path.exists():
            versioned_path = self.history_manager.build_non_overwriting_path(target_path)
            msg = QMessageBox(self)
            msg.setWindowTitle("Archivo existente detectado")
            msg.setIcon(QMessageBox.Icon.Warning)
            msg.setText(
                f"Ya existe un PDF generado con el nombre:\n\n{target_path.name}\n\n"
                f"Carpeta: {target_path.parent}"
            )
            msg.setInformativeText(
                "Para evitar sobrescribir recibos anteriores por accidente, elija cómo continuar:"
            )
            btn_new_ver = msg.addButton(
                f"Guardar nueva versión ({versioned_path.name})",
                QMessageBox.ButtonRole.AcceptRole,
            )
            btn_overwrite = msg.addButton(
                "Sobrescribir archivo anterior",
                QMessageBox.ButtonRole.DestructiveRole,
            )
            btn_cancel = msg.addButton("Cancelar", QMessageBox.ButtonRole.RejectRole)
            msg.setDefaultButton(btn_new_ver)
            msg.exec()

            clicked = msg.clickedButton()
            if clicked == btn_cancel:
                return
            if clicked == btn_new_ver:
                target_path = versioned_path
            elif clicked == btn_overwrite:
                pass

        self.selected_year = year
        self.selected_month = month_num
        self.resolved_output_path = target_path
        self.confirmed_generate = True
        self.accept()


class PdfViewerDialog(QDialog):
    """Visor rápido multipágina integrado para consultar PDFs del historial."""

    def __init__(self, pdf_path: Path, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.pdf_path = Path(pdf_path)
        self.current_page = 0
        self.total_pages = 1
        self.zoom = 1.35

        self.setWindowTitle(f"Vista Previa — {self.pdf_path.name}")
        self.resize(860, 820)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(14, 12, 14, 12)
        layout.setSpacing(10)

        bar = QHBoxLayout()
        self.btn_prev = QPushButton("◀ Página anterior")
        self.btn_prev.clicked.connect(self._prev_page)
        self.lbl_page = QLabel("Página 1 / 1")
        self.lbl_page.setStyleSheet("font-weight: 700; color: #18324b;")
        self.btn_next = QPushButton("Página siguiente ▶")
        self.btn_next.clicked.connect(self._next_page)

        self.btn_open_ext = QPushButton("Abrir en visor externo")
        self.btn_open_ext.clicked.connect(lambda: open_file_in_os(self.pdf_path))

        bar.addWidget(self.btn_prev)
        bar.addWidget(self.lbl_page)
        bar.addWidget(self.btn_next)
        bar.addStretch(1)
        bar.addWidget(self.btn_open_ext)
        layout.addLayout(bar)

        self.scroll = QScrollArea()
        self.scroll.setObjectName("PdfPreviewScroll")
        self.scroll.setWidgetResizable(True)
        self.scroll.setAlignment(Qt.AlignmentFlag.AlignCenter)

        self.img_label = QLabel()
        self.img_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.scroll.setWidget(self.img_label)
        layout.addWidget(self.scroll, 1)

        self._render_page()

    def _render_page(self) -> None:
        png_bytes, total = render_pdf_file_page_to_png(
            self.pdf_path, page_index=self.current_page, zoom=self.zoom
        )
        self.total_pages = total
        qimg = QImage.fromData(png_bytes, "PNG")
        pixmap = QPixmap.fromImage(qimg)
        self.img_label.setPixmap(pixmap)
        self.img_label.setFixedSize(pixmap.size())
        self.lbl_page.setText(f"Página {self.current_page + 1} / {self.total_pages}")
        self.btn_prev.setEnabled(self.current_page > 0)
        self.btn_next.setEnabled(self.current_page < self.total_pages - 1)

    def _prev_page(self) -> None:
        if self.current_page > 0:
            self.current_page -= 1
            self._render_page()

    def _next_page(self) -> None:
        if self.current_page < self.total_pages - 1:
            self.current_page += 1
            self._render_page()
