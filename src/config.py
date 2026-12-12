"""Configuración centralizada, rutas y reglas de negocio para la conciliación bancaria."""

from pathlib import Path

# Rutas del proyecto
BASE_DIR = Path(__file__).resolve().parent.parent
DATA_RAW_DIR = BASE_DIR / "data" / "raw"
OUTPUT_DIR = BASE_DIR / "output"
REPORTS_DIR = BASE_DIR / "reports"
DOCS_IMG_DIR = BASE_DIR / "docs" / "img"

# Archivos de entrada y salida
ERP_CSV_PATH = DATA_RAW_DIR / "libro_contable.csv"
BANK_CSV_PATH = DATA_RAW_DIR / "extracto_bancario.csv"
DB_PATH = OUTPUT_DIR / "conciliacion.db"
EXCEL_REPORT_PATH = OUTPUT_DIR / "reporte_conciliacion_bancaria.xlsx"
SUMMARY_JSON_PATH = REPORTS_DIR / "resumen_conciliacion.json"

# Parámetros de generación sintética reproducible
SEED = 42
COMPANY_NAME = "Comercializadora Caribe S.A.S."
PERIOD_LABEL = "Marzo 2026"
PERIOD_YEAR = 2026
PERIOD_MONTH = 3
N_BASE_TRANSACTIONS = 3000

# Reglas de tolerancia de conciliación
# Ventana de días para reconocer partidas en tránsito (ej. cheques o ACH interbancarios)
TIMING_WINDOW_DAYS = 3
# Tolerancia de monto en COP para coincidencia exacta (0 = exige exactitud al peso)
AMOUNT_TOLERANCE_COP = 0.0

# Categorías estandarizadas de resultado de conciliación
CAT_CONCILIADA = "Conciliada"
CAT_DIF_FECHA = "Diferencia de fecha (tránsito)"
CAT_DIF_MONTO = "Diferencia de monto"
CAT_DUPLICADO = "Duplicado"
CAT_FALTANTE_BANCO = "Faltante en extracto bancario"
CAT_FALTANTE_ERP = "Faltante en libro contable"

CATEGORIES = [
    CAT_CONCILIADA,
    CAT_DIF_FECHA,
    CAT_DIF_MONTO,
    CAT_DUPLICADO,
    CAT_FALTANTE_BANCO,
    CAT_FALTANTE_ERP,
]


def ensure_directories() -> None:
    """Crea las carpetas de datos, salidas, reportes y gráficos si no existen."""
    for directory in (DATA_RAW_DIR, OUTPUT_DIR, REPORTS_DIR, DOCS_IMG_DIR):
        directory.mkdir(parents=True, exist_ok=True)
