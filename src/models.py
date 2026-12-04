"""Modelos de datos para empleados, lotes de liquidación, alertas e historial."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Dict, List, Optional


@dataclass
class ValidationIssue:
    """Representa una advertencia o error detectado al leer la planilla."""

    severity: str  # "warning" | "error" | "info"
    message: str
    row_number: Optional[int] = None
    employee_name: Optional[str] = None


@dataclass
class EmployeeRecord:
    """Registro individual de un empleado leído desde el Excel."""

    row_number: int
    empleado: str

    # Horas normales (B, C, D)
    valor_hs_normal: float = 0.0
    cant_hs_normal: float = 0.0
    importe_hs_normal: float = 0.0

    # Horas nocturnas (E, F, G)
    valor_hs_nocturna: float = 0.0
    cant_hs_nocturna: float = 0.0
    importe_hs_nocturna: float = 0.0

    # Horas extras al 50% (K, L)
    cant_hs_extra_50: float = 0.0
    valor_hs_extra_50: float = 0.0
    importe_hs_extra_50: float = 0.0

    # Horas extras al 100% (N, O)
    cant_hs_extra_100: float = 0.0
    valor_hs_extra_100: float = 0.0
    importe_hs_extra_100: float = 0.0

    # Otros conceptos (H, I, J, M, P, R, S)
    bonificaciones_viaticos: float = 0.0
    premio_puntualidad: float = 0.0
    premio_asistencia: float = 0.0
    adicional_obra_social: float = 0.0
    ajuste_primera_quincena: float = 0.0
    bono_covid: float = 0.0
    redondeo: float = 0.0

    # Descuentos (dinámicos si existen en el Excel; si no, 0.0)
    desc_vale: float = 0.0
    otros_descuentos: float = 0.0
    detalle_otros_descuentos: Dict[str, float] = field(default_factory=dict)

    # Totales originales del Excel (Q, T)
    subtotal: float = 0.0
    total_a_pagar: float = 0.0

    # Metadatos para empleados con múltiples registros en la misma planilla
    occurrence_index: int = 1
    occurrence_total: int = 1

    # Alertas específicas de este registro
    issues: List[ValidationIssue] = field(default_factory=list)

    @property
    def display_title(self) -> str:
        """Título del empleado tal como se imprime en el recibo PDF."""
        if self.occurrence_total > 1:
            return (
                f"{self.empleado} — registro "
                f"{self.occurrence_index} de {self.occurrence_total}"
            )
        return self.empleado

    @property
    def has_warnings(self) -> bool:
        return any(issue.severity in ("warning", "error") for issue in self.issues)


@dataclass
class PayrollBatch:
    """Lote completo procesado desde un archivo Excel."""

    source_file_path: str
    source_file_name: str
    sheet_name: str
    periodo_raw: str
    periodo_display: str
    year: int
    month_number: int
    month_name: str
    ajuste_quincena_label: str = "Ajuste primera quincena"
    has_discount_columns: bool = False
    detected_discount_columns: List[str] = field(default_factory=list)
    employees: List[EmployeeRecord] = field(default_factory=list)
    issues: List[ValidationIssue] = field(default_factory=list)

    @property
    def employee_count(self) -> int:
        return len(self.employees)

    @property
    def total_general(self) -> float:
        return sum(emp.total_a_pagar for emp in self.employees)

    @property
    def all_issues(self) -> List[ValidationIssue]:
        combined = list(self.issues)
        for emp in self.employees:
            combined.extend(emp.issues)
        return combined


@dataclass
class HistoryEntry:
    """Registro persistido en el Historial de Recibos por Mes."""

    id: Optional[int]
    excel_filename: str
    excel_path: str
    periodo: str
    year: int
    month_number: int
    month_name: str
    generated_at: str  # ISO o YYYY-MM-DD HH:MM:SS
    employee_count: int
    total_general: float
    pdf_filename: str
    pdf_path: str
