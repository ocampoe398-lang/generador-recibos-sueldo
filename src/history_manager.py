"""Gestión de carpetas RECIBOS/<AÑO>/<MES>/ e historial persistente en SQLite."""

from __future__ import annotations

import datetime
import sqlite3
from pathlib import Path
from typing import List, Optional

from src.config import MONTHS_ES, get_history_db_path, get_recibos_root_dir
from src.formatting import build_default_pdf_filename
from src.models import HistoryEntry, PayrollBatch


class HistoryManager:
    """Administra el almacenamiento organizado por año/mes y el historial de recibos."""

    def __init__(self, db_path: Optional[Path] = None, recibos_root: Optional[Path] = None):
        self.db_path = Path(db_path) if db_path else get_history_db_path()
        self.recibos_root = Path(recibos_root) if recibos_root else get_recibos_root_dir()
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self.recibos_root.mkdir(parents=True, exist_ok=True)
        self._init_db()

    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(str(self.db_path))
        conn.row_factory = sqlite3.Row
        return conn

    def _init_db(self) -> None:
        with self._connect() as conn:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS historial_recibos (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    excel_filename TEXT NOT NULL,
                    excel_path TEXT NOT NULL,
                    periodo TEXT NOT NULL,
                    year INTEGER NOT NULL,
                    month_number INTEGER NOT NULL,
                    month_name TEXT NOT NULL,
                    generated_at TEXT NOT NULL,
                    employee_count INTEGER NOT NULL,
                    total_general REAL NOT NULL DEFAULT 0.0,
                    pdf_filename TEXT NOT NULL,
                    pdf_path TEXT NOT NULL
                )
                """
            )
            conn.commit()

    def get_period_folder(self, year: int, month_number: int) -> Path:
        """Devuelve (y crea si no existe) la carpeta RECIBOS/<AÑO>/<MES>/."""
        month_name = MONTHS_ES.get(month_number, "MES")
        folder = self.recibos_root / str(year) / month_name
        folder.mkdir(parents=True, exist_ok=True)
        return folder

    def build_target_pdf_path(
        self,
        periodo_display: str,
        year: int,
        month_number: int,
        custom_filename: Optional[str] = None,
    ) -> Path:
        """Calcula la ruta final sugerida dentro de RECIBOS/<AÑO>/<MES>/."""
        month_name = MONTHS_ES.get(month_number, "MES")
        folder = self.get_period_folder(year, month_number)
        filename = custom_filename or build_default_pdf_filename(
            periodo_display, year, month_name
        )
        if not filename.lower().endswith(".pdf"):
            filename += ".pdf"
        return folder / filename

    @staticmethod
    def build_non_overwriting_path(target_path: Path) -> Path:
        """Devuelve un nombre versionado (_v2, _v3, ...) para no sobrescribir."""
        if not target_path.exists():
            return target_path
        stem = target_path.stem
        suffix = target_path.suffix or ".pdf"
        parent = target_path.parent
        counter = 2
        while True:
            candidate = parent / f"{stem}_v{counter}{suffix}"
            if not candidate.exists():
                return candidate
            counter += 1

    def record_generation(
        self,
        batch: PayrollBatch,
        pdf_path: Path,
        year: int,
        month_number: int,
    ) -> HistoryEntry:
        """Guarda un nuevo registro en el historial tras generar el PDF definitivo."""
        month_name = MONTHS_ES.get(month_number, batch.month_name)
        now_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        resolved_pdf = Path(pdf_path).resolve()

        with self._connect() as conn:
            cursor = conn.execute(
                """
                INSERT INTO historial_recibos (
                    excel_filename,
                    excel_path,
                    periodo,
                    year,
                    month_number,
                    month_name,
                    generated_at,
                    employee_count,
                    total_general,
                    pdf_filename,
                    pdf_path
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    batch.source_file_name,
                    batch.source_file_path,
                    batch.periodo_display,
                    year,
                    month_number,
                    month_name,
                    now_str,
                    batch.employee_count,
                    batch.total_general,
                    resolved_pdf.name,
                    str(resolved_pdf),
                ),
            )
            conn.commit()
            entry_id = cursor.lastrowid

        return HistoryEntry(
            id=entry_id,
            excel_filename=batch.source_file_name,
            excel_path=batch.source_file_path,
            periodo=batch.periodo_display,
            year=year,
            month_number=month_number,
            month_name=month_name,
            generated_at=now_str,
            employee_count=batch.employee_count,
            total_general=batch.total_general,
            pdf_filename=resolved_pdf.name,
            pdf_path=str(resolved_pdf),
        )

    def list_entries(
        self,
        year: Optional[int] = None,
        month_number: Optional[int] = None,
        search_text: str = "",
    ) -> List[HistoryEntry]:
        """Consulta el historial filtrando opcionalmente por año, mes y texto."""
        clauses: List[str] = []
        params: List[object] = []

        if year is not None:
            clauses.append("year = ?")
            params.append(year)
        if month_number is not None:
            clauses.append("month_number = ?")
            params.append(month_number)
        if search_text.strip():
            like = f"%{search_text.strip()}%"
            clauses.append(
                "(periodo LIKE ? OR excel_filename LIKE ? OR pdf_filename LIKE ? OR month_name LIKE ?)"
            )
            params.extend([like, like, like, like])

        where_sql = f"WHERE {' AND '.join(clauses)}" if clauses else ""
        query = f"""
            SELECT *
            FROM historial_recibos
            {where_sql}
            ORDER BY generated_at DESC, id DESC
        """

        with self._connect() as conn:
            rows = conn.execute(query, params).fetchall()

        return [
            HistoryEntry(
                id=row["id"],
                excel_filename=row["excel_filename"],
                excel_path=row["excel_path"],
                periodo=row["periodo"],
                year=row["year"],
                month_number=row["month_number"],
                month_name=row["month_name"],
                generated_at=row["generated_at"],
                employee_count=row["employee_count"],
                total_general=row["total_general"],
                pdf_filename=row["pdf_filename"],
                pdf_path=row["pdf_path"],
            )
            for row in rows
        ]

    def get_available_years(self) -> List[int]:
        """Devuelve la lista de años presentes en el historial (descendente)."""
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT DISTINCT year FROM historial_recibos ORDER BY year DESC"
            ).fetchall()
        return [int(row["year"]) for row in rows]

    def delete_entry(self, entry_id: int) -> None:
        """Elimina una entrada del historial (no borra el archivo PDF del disco)."""
        with self._connect() as conn:
            conn.execute("DELETE FROM historial_recibos WHERE id = ?", (entry_id,))
            conn.commit()
