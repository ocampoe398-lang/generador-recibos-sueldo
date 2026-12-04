"""Hoja de estilos QSS corporativa moderna para PySide6."""

APP_STYLESHEET = """
QMainWindow, QDialog {
    background-color: #f3f6fa;
    color: #102a43;
    font-family: "Segoe UI", Arial, sans-serif;
    font-size: 13px;
}

QWidget {
    font-family: "Segoe UI", Arial, sans-serif;
    color: #102a43;
}

/* Header superior corporativo */
#AppHeader {
    background-color: #18324b;
    border-bottom: 3px solid #2b547e;
}

#AppTitle {
    color: #ffffff;
    font-size: 20px;
    font-weight: 700;
    letter-spacing: 0.2px;
}

#AppSubtitle {
    color: #cbd5e1;
    font-size: 12px;
}

/* Tarjetas blancas */
QFrame[card="true"] {
    background-color: #ffffff;
    border: 1px solid #d9e2ec;
    border-radius: 10px;
}

QFrame[kpi="true"] {
    background-color: #ffffff;
    border: 1px solid #d9e2ec;
    border-radius: 10px;
}

QLabel[kpiLabel="true"] {
    color: #627d98;
    font-size: 11px;
    font-weight: 600;
    text-transform: uppercase;
}

QLabel[kpiValue="true"] {
    color: #18324b;
    font-size: 18px;
    font-weight: 700;
}

QLabel[sectionTitle="true"] {
    color: #18324b;
    font-size: 14px;
    font-weight: 700;
}

QLabel[muted="true"] {
    color: #536273;
    font-size: 12px;
}

/* Pestañas principales */
QTabWidget::pane {
    border: none;
    background-color: #f3f6fa;
}

QTabBar::tab {
    background-color: #e6edf3;
    color: #334e68;
    padding: 10px 22px;
    margin-right: 4px;
    border-top-left-radius: 8px;
    border-top-right-radius: 8px;
    font-weight: 600;
    font-size: 13px;
}

QTabBar::tab:selected {
    background-color: #ffffff;
    color: #18324b;
    border: 1px solid #d9e2ec;
    border-bottom: 2px solid #18324b;
}

QTabBar::tab:hover:!selected {
    background-color: #d9e2ec;
}

/* Botones */
QPushButton {
    background-color: #ffffff;
    color: #18324b;
    border: 1px solid #bcccdc;
    border-radius: 7px;
    padding: 8px 16px;
    font-weight: 600;
    font-size: 13px;
}

QPushButton:hover {
    background-color: #f0f4f8;
    border-color: #829ab1;
}

QPushButton:pressed {
    background-color: #d9e2ec;
}

QPushButton:disabled {
    background-color: #edf2f7;
    color: #9fb3c8;
    border-color: #d9e2ec;
}

/* Botón grande principal (CARGAR ARCHIVO EXCEL) */
QPushButton[variant="hero"] {
    background-color: #18324b;
    color: #ffffff;
    border: none;
    border-radius: 8px;
    padding: 13px 24px;
    font-size: 14px;
    font-weight: 700;
}

QPushButton[variant="hero"]:hover {
    background-color: #23476b;
}

QPushButton[variant="hero"]:pressed {
    background-color: #102336;
}

/* Botón acción primaria (PROCESAR / GENERAR) */
QPushButton[variant="primary"] {
    background-color: #1d4ed8;
    color: #ffffff;
    border: none;
    border-radius: 8px;
    padding: 10px 20px;
    font-size: 13px;
    font-weight: 700;
}

QPushButton[variant="primary"]:hover {
    background-color: #1e40af;
}

QPushButton[variant="primary"]:disabled {
    background-color: #cbd5e1;
    color: #64748b;
}

/* Botón éxito (GENERAR PDF DEFINITIVO) */
QPushButton[variant="success"] {
    background-color: #15803d;
    color: #ffffff;
    border: none;
    border-radius: 8px;
    padding: 11px 22px;
    font-size: 13px;
    font-weight: 700;
}

QPushButton[variant="success"]:hover {
    background-color: #166534;
}

QPushButton[variant="success"]:disabled {
    background-color: #cbd5e1;
    color: #64748b;
}

/* Botón peligro/cancelar */
QPushButton[variant="dangerOutline"] {
    background-color: #ffffff;
    color: #b91c1c;
    border: 1px solid #fca5a5;
    border-radius: 8px;
    padding: 10px 18px;
    font-weight: 600;
}

QPushButton[variant="dangerOutline"]:hover {
    background-color: #fef2f2;
    border-color: #ef4444;
}

/* Inputs y Combos */
QLineEdit, QComboBox, QSpinBox {
    background-color: #ffffff;
    border: 1px solid #cbd5e1;
    border-radius: 6px;
    padding: 6px 10px;
    font-size: 13px;
    color: #102a43;
}

QLineEdit:focus, QComboBox:focus, QSpinBox:focus {
    border: 1.5px solid #1d4ed8;
}

/* Tablas */
QTableWidget {
    background-color: #ffffff;
    alternate-background-color: #f8fafc;
    gridline-color: #e2e8f0;
    border: 1px solid #d9e2ec;
    border-radius: 8px;
    selection-background-color: #dbeafe;
    selection-color: #102a43;
    font-size: 12.5px;
}

QHeaderView::section {
    background-color: #18324b;
    color: #ffffff;
    padding: 8px 10px;
    border: none;
    border-right: 1px solid #2b4c6e;
    font-weight: 600;
    font-size: 12px;
}

QTableWidget::item {
    padding: 5px 8px;
}

/* Lista de empleados en vista previa */
QListWidget {
    background-color: #ffffff;
    border: 1px solid #d9e2ec;
    border-radius: 8px;
    padding: 4px;
    font-size: 13px;
}

QListWidget::item {
    padding: 8px 10px;
    border-radius: 6px;
    margin: 1px 0px;
}

QListWidget::item:selected {
    background-color: #18324b;
    color: #ffffff;
    font-weight: 600;
}

QListWidget::item:hover:!selected {
    background-color: #edf2f7;
}

/* Barra de progreso */
QProgressBar {
    border: 1px solid #cbd5e1;
    border-radius: 7px;
    background-color: #e2e8f0;
    text-align: center;
    height: 22px;
    font-weight: 600;
    color: #102a43;
}

QProgressBar::chunk {
    background-color: #18324b;
    border-radius: 6px;
}

/* Área de vista previa de PDF */
QScrollArea#PdfPreviewScroll {
    background-color: #cbd5e1;
    border: 1px solid #94a3b8;
    border-radius: 8px;
}

/* Banners de estado */
QLabel[badge="neutral"] {
    background-color: #e2e8f0;
    color: #334155;
    padding: 4px 10px;
    border-radius: 10px;
    font-size: 11.5px;
    font-weight: 600;
}

QLabel[badge="ok"] {
    background-color: #dcfce7;
    color: #166534;
    padding: 4px 10px;
    border-radius: 10px;
    font-size: 11.5px;
    font-weight: 600;
}

QLabel[badge="warn"] {
    background-color: #fef3c7;
    color: #92400e;
    padding: 4px 10px;
    border-radius: 10px;
    font-size: 11.5px;
    font-weight: 600;
}

QLabel[badge="error"] {
    background-color: #fee2e2;
    color: #991b1b;
    padding: 4px 10px;
    border-radius: 10px;
    font-size: 11.5px;
    font-weight: 600;
}
"""
