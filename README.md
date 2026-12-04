# Generador de Recibos de Sueldo

Aplicación de escritorio para Windows desarrollada en **Python + PySide6 (Qt)** para automatizar mensualmente la generación de recibos de haberes en formato **PDF A4 vertical** a partir de planillas Excel (`.xlsx`), operando 100% de forma local y sin conexión a Internet.

## Características principales

- **Lectura flexible de planillas Excel (`.xlsx`):** detecta automáticamente la hoja de liquidación, período, encabezados y registros usando `pandas` y `openpyxl`.
- **Conservación exacta de importes originales:** mantiene sin alteraciones los valores provenientes de la planilla y calcula de forma segura el valor hora de extras al 50% y 100% evitando divisiones por cero.
- **Soporte para columnas dinámicas de descuentos:** contempla `DESC. DE VALE` y otros descuentos informados en el archivo.
- **Plantilla fija A4 vertical:** un recibo por página generado con `ReportLab`.
- **Vista previa obligatoria antes de emitir:** renderizado real del PDF en memoria con `PyMuPDF` para revisar empleado por empleado, advertencias y registros duplicados.
- **Historial persistente en SQLite:** almacena automáticamente cada emisión organizada en `RECIBOS/<AÑO>/<MES>/` con protección contra sobrescritura (`_v2.pdf`) y consulta histórica.
- **Empaquetado portable (`.exe`):** compilación a ejecutable independiente para Windows mediante `PyInstaller`.

## Stack tecnológico

- **Lenguaje:** Python 3.12+
- **Interfaz de escritorio:** PySide6 (Qt)
- **Procesamiento de datos:** Pandas, OpenPyXL
- **Generación y vista previa PDF:** ReportLab, PyMuPDF, Pillow
- **Persistencia local:** SQLite
- **Distribución:** PyInstaller

## Estructura del proyecto

```text
generador-recibos-sueldo/
├── app.py                  # Punto de entrada de la aplicación
├── build_exe.py            # Script de compilación a ejecutable Windows (.exe)
├── requirements.txt        # Dependencias Python
├── assets/                 # Ícono de la aplicación
├── src/
│   ├── config.py           # Configuración y rutas portables
│   ├── models.py           # Modelos de datos del lote y empleados
│   ├── excel_processor.py  # Lectura y normalización de planillas .xlsx
│   ├── formatting.py       # Formato monetario y fechas
│   ├── pdf_generator.py    # Maquetación PDF A4 y render de vista previa
│   ├── history_manager.py  # Persistencia SQLite y gestión de carpetas Año/Mes
│   └── ui/                 # Ventana principal, vista previa e historial (PySide6)
└── tests/
    └── test_excel_and_pdf.py  # Pruebas automatizadas con datos ficticios
```

## Ejecución local

```powershell
python -m venv .venv
.\.venv\Scripts\activate
pip install -r requirements.txt
python app.py
```

## Ejecutar pruebas automatizadas

Las pruebas utilizan datos 100% ficticios en memoria/archivos temporales:

```powershell
python tests/test_excel_and_pdf.py
```

## Compilar ejecutable Windows (`.exe`)

```powershell
python build_exe.py
```

---

Desarrollado por **Emanuel Zacarías Ocampo** · [Portafolio](https://ocampoe398-lang.github.io) · [LinkedIn](https://www.linkedin.com/in/emanuel-ocampo-56b401230)
