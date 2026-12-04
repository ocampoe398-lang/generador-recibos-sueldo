"""Sección HISTORIAL DE RECIBOS: consulta por mes/año, apertura, reimpresión y carpetas."""

from __future__ import annotations

from pathlib import Path
from typing import List, Optional

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QComboBox,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from src.config import MONTHS_ES
from src.formatting import format_currency
from src.history_manager import HistoryManager
from src.models import HistoryEntry
from src.os_utils import open_file_in_os, open_folder_in_explorer, print_pdf_in_windows
from src.ui.preview_dialog import PdfViewerDialog


class HistoryWidget(QWidget):
    """Pestaña de Historial de Recibos organizados por año y mes."""

    def __init__(self, history_manager: HistoryManager, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.history_manager = history_manager
        self._entries: List[HistoryEntry] = []
        self._build_ui()
        self.refresh_history()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(18, 16, 18, 16)
        root.setSpacing(12)

        # ------------------------------------------------------------------
        # Tarjeta de filtros (Año, Mes, búsqueda libre)
        # ------------------------------------------------------------------
        filter_card = QFrame()
        filter_card.setProperty("card", True)
        filter_layout = QVBoxLayout(filter_card)
        filter_layout.setContentsMargins(16, 12, 16, 12)
        filter_layout.setSpacing(10)

        top_row = QHBoxLayout()
        title = QLabel("HISTORIAL DE RECIBOS POR MES")
        title.setProperty("sectionTitle", True)
        top_row.addWidget(title)
        top_row.addStretch(1)

        self.lbl_summary = QLabel("0 registros encontrados")
        self.lbl_summary.setProperty("badge", "neutral")
        top_row.addWidget(self.lbl_summary)
        filter_layout.addLayout(top_row)

        controls = QHBoxLayout()
        controls.setSpacing(10)

        controls.addWidget(QLabel("Año:"))
        self.combo_year = QComboBox()
        self.combo_year.setMinimumWidth(105)
        self.combo_year.currentIndexChanged.connect(self._load_filtered_entries)
        controls.addWidget(self.combo_year)

        controls.addWidget(QLabel("Mes:"))
        self.combo_month = QComboBox()
        self.combo_month.setMinimumWidth(140)
        self.combo_month.addItem("Todos los meses", None)
        for num in range(1, 13):
            self.combo_month.addItem(MONTHS_ES[num], num)
        self.combo_month.currentIndexChanged.connect(self._load_filtered_entries)
        controls.addWidget(self.combo_month)

        self.search_box = QLineEdit()
        self.search_box.setPlaceholderText(
            "Buscar por período, archivo Excel o nombre de PDF..."
        )
        self.search_box.textChanged.connect(self._load_filtered_entries)
        controls.addWidget(self.search_box, 1)

        self.btn_clear = QPushButton("Limpiar filtros")
        self.btn_clear.clicked.connect(self._clear_filters)
        controls.addWidget(self.btn_clear)

        self.btn_refresh = QPushButton("Actualizar")
        self.btn_refresh.clicked.connect(self.refresh_history)
        controls.addWidget(self.btn_refresh)

        filter_layout.addLayout(controls)
        root.addWidget(filter_card)

        # ------------------------------------------------------------------
        # Tabla de historial
        # ------------------------------------------------------------------
        table_card = QFrame()
        table_card.setProperty("card", True)
        table_layout = QVBoxLayout(table_card)
        table_layout.setContentsMargins(14, 14, 14, 14)
        table_layout.setSpacing(10)

        self.table = QTableWidget(0, 8)
        self.table.setHorizontalHeaderLabels(
            [
                "Fecha y hora",
                "Período de liquidación",
                "Año / Mes",
                "Empleados",
                "Total general",
                "Archivo Excel origen",
                "Archivo PDF generado",
                "Ubicación",
            ]
        )
        self.table.setAlternatingRowColors(True)
        self.table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.table.setSelectionMode(QTableWidget.SelectionMode.SingleSelection)
        self.table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.table.verticalHeader().setVisible(False)
        self.table.itemSelectionChanged.connect(self._update_action_buttons)
        self.table.cellDoubleClicked.connect(lambda *_: self._open_selected_pdf())

        header = self.table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(3, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(4, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(5, QHeaderView.ResizeMode.Interactive)
        header.setSectionResizeMode(6, QHeaderView.ResizeMode.Interactive)
        header.setSectionResizeMode(7, QHeaderView.ResizeMode.Stretch)
        self.table.setColumnWidth(5, 190)
        self.table.setColumnWidth(6, 230)

        table_layout.addWidget(self.table, 1)

        # Barra de acciones sobre el registro seleccionado
        actions_row = QHBoxLayout()
        actions_row.setSpacing(10)

        self.btn_open_pdf = QPushButton("Abrir PDF")
        self.btn_open_pdf.setProperty("variant", "primary")
        self.btn_open_pdf.clicked.connect(self._open_selected_pdf)

        self.btn_preview_pdf = QPushButton("Vista previa rápida")
        self.btn_preview_pdf.clicked.connect(self._preview_selected_pdf)

        self.btn_print_pdf = QPushButton("Volver a imprimir")
        self.btn_print_pdf.clicked.connect(self._print_selected_pdf)

        self.btn_open_folder = QPushButton("Abrir carpeta del archivo")
        self.btn_open_folder.clicked.connect(self._open_selected_folder)

        self.btn_open_root = QPushButton("Abrir carpeta raíz RECIBOS/")
        self.btn_open_root.clicked.connect(
            lambda: open_folder_in_explorer(self.history_manager.recibos_root)
        )

        actions_row.addWidget(self.btn_open_pdf)
        actions_row.addWidget(self.btn_preview_pdf)
        actions_row.addWidget(self.btn_print_pdf)
        actions_row.addWidget(self.btn_open_folder)
        actions_row.addStretch(1)
        actions_row.addWidget(self.btn_open_root)

        table_layout.addLayout(actions_row)
        root.addWidget(table_card, 1)

        self._update_action_buttons()

    def refresh_history(self) -> None:
        """Recarga los años disponibles y vuelve a consultar la base de historial."""
        selected_year = self.combo_year.currentData()
        years = self.history_manager.get_available_years()

        self.combo_year.blockSignals(True)
        self.combo_year.clear()
        self.combo_year.addItem("Todos los años", None)
        for yr in years:
            self.combo_year.addItem(str(yr), yr)
        if selected_year in years:
            self.combo_year.setCurrentIndex(years.index(selected_year) + 1)
        self.combo_year.blockSignals(False)

        self._load_filtered_entries()

    def _clear_filters(self) -> None:
        self.combo_year.setCurrentIndex(0)
        self.combo_month.setCurrentIndex(0)
        self.search_box.clear()
        self._load_filtered_entries()

    def _load_filtered_entries(self) -> None:
        year = self.combo_year.currentData()
        month = self.combo_month.currentData()
        query = self.search_box.text()

        self._entries = self.history_manager.list_entries(
            year=year, month_number=month, search_text=query
        )
        self.table.setRowCount(len(self._entries))

        total_recibos = 0
        for row_idx, entry in enumerate(self._entries):
            total_recibos += entry.employee_count
            exists = Path(entry.pdf_path).exists()
            location_text = entry.pdf_path if exists else f"[Archivo movido/eliminado] {entry.pdf_path}"

            values = [
                entry.generated_at,
                entry.periodo,
                f"{entry.year} / {entry.month_name}",
                str(entry.employee_count),
                format_currency(entry.total_general),
                entry.excel_filename,
                entry.pdf_filename,
                location_text,
            ]
            for col_idx, val in enumerate(values):
                item = QTableWidgetItem(val)
                if col_idx in (3, 4):
                    item.setTextAlignment(
                        Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter
                    )
                if not exists:
                    item.setForeground(QColor("#991b1b"))
                self.table.setItem(row_idx, col_idx, item)

        self.lbl_summary.setText(
            f"{len(self._entries)} generación(es) · {total_recibos} recibo(s)"
        )
        self._update_action_buttons()

    def _get_selected_entry(self) -> Optional[HistoryEntry]:
        row = self.table.currentRow()
        if 0 <= row < len(self._entries):
            return self._entries[row]
        return None

    def _update_action_buttons(self) -> None:
        has_sel = self._get_selected_entry() is not None
        self.btn_open_pdf.setEnabled(has_sel)
        self.btn_preview_pdf.setEnabled(has_sel)
        self.btn_print_pdf.setEnabled(has_sel)
        self.btn_open_folder.setEnabled(has_sel)

    def _open_selected_pdf(self) -> None:
        entry = self._get_selected_entry()
        if not entry:
            return
        try:
            open_file_in_os(entry.pdf_path)
        except Exception as exc:
            QMessageBox.warning(self, "No se pudo abrir el PDF", str(exc))

    def _preview_selected_pdf(self) -> None:
        entry = self._get_selected_entry()
        if not entry:
            return
        pdf_path = Path(entry.pdf_path)
        if not pdf_path.exists():
            QMessageBox.warning(
                self,
                "Archivo no encontrado",
                f"El archivo PDF ya no se encuentra en:\n{pdf_path}",
            )
            return
        viewer = PdfViewerDialog(pdf_path, parent=self)
        viewer.exec()

    def _print_selected_pdf(self) -> None:
        entry = self._get_selected_entry()
        if not entry:
            return
        pdf_path = Path(entry.pdf_path)
        if not pdf_path.exists():
            QMessageBox.warning(
                self,
                "Archivo no encontrado",
                f"No se encontró el PDF para imprimir:\n{pdf_path}",
            )
            return
        try:
            print_pdf_in_windows(pdf_path)
            QMessageBox.information(
                self,
                "Impresión enviada",
                f"Se envió a imprimir el archivo:\n{pdf_path.name}",
            )
        except OSError:
            # Algunos visores PDF (como Edge) no registran el verbo 'print' en Windows;
            # en ese caso abrimos el PDF para imprimir con Ctrl+P sin fallar.
            reply = QMessageBox.question(
                self,
                "Imprimir recibo",
                "El visor PDF predeterminado de Windows no admite impresión directa automática.\n\n"
                "¿Desea abrir el PDF ahora para imprimirlo (Ctrl + P)?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            )
            if reply == QMessageBox.StandardButton.Yes:
                open_file_in_os(pdf_path)
        except Exception as exc:
            QMessageBox.warning(self, "Error al imprimir", str(exc))

    def _open_selected_folder(self) -> None:
        entry = self._get_selected_entry()
        if not entry:
            return
        pdf_path = Path(entry.pdf_path)
        if pdf_path.exists():
            open_folder_in_explorer(pdf_path, select_file=True)
        elif pdf_path.parent.exists():
            open_folder_in_explorer(pdf_path.parent, select_file=False)
        else:
            open_folder_in_explorer(self.history_manager.recibos_root, select_file=False)
