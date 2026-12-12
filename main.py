"""Punto de entrada único del pipeline de conciliación bancaria automatizada.

Ejecuta secuencialmente:
1. Generación reproducible de libros sintéticos (ERP y Extracto Bancario).
2. Conciliación multipaso + persistencia en SQLite y resumen JSON.
3. Generación de gráficos ejecutivos PNG en `docs/img/`.
4. Construcción del reporte Excel con fórmulas dinámicas en `output/`.
"""

from __future__ import annotations

from src.charts import generate_charts
from src.config import (
    BANK_CSV_PATH,
    DB_PATH,
    ERP_CSV_PATH,
    EXCEL_REPORT_PATH,
    SUMMARY_JSON_PATH,
    ensure_directories,
)
from src.excel_report import generate_excel_report
from src.generate_data import generate_synthetic_ledgers
from src.reconcile import run_reconciliation


def main() -> None:
    """Ejecuta el flujo completo de extremo a extremo."""
    ensure_directories()

    print("[1/4] Generando datos sintéticos (ERP y Extracto Bancario)...")
    erp_df, bank_df = generate_synthetic_ledgers()
    print(f"      -> ERP: {len(erp_df):,} registros ({ERP_CSV_PATH.name})")
    print(f"      -> Banco: {len(bank_df):,} registros ({BANK_CSV_PATH.name})")

    print("[2/4] Ejecutando motor de conciliación multipaso...")
    detail_df, summary = run_reconciliation()
    print(
        f"      -> Partidas procesadas: {summary['total_partidas_conciliacion']:,} | "
        f"Tasa exacta: {summary['tasa_conciliacion_exacta_pct']:.2f}% | "
        f"Partidas abiertas: {summary['partidas_abiertas']:,}"
    )
    print(f"      -> Auditoría SQLite: {DB_PATH}")
    print(f"      -> Resumen JSON: {SUMMARY_JSON_PATH}")

    print("[3/4] Generando gráficos ejecutivos en docs/img/...")
    chart_paths = generate_charts(detail_df, summary)
    for path in chart_paths:
        print(f"      -> {path}")

    print("[4/4] Generando reporte Excel con fórmulas dinámicas...")
    excel_path = generate_excel_report(detail_df)
    print(f"      -> {excel_path}")
    print("\nPipeline finalizado con éxito.")


if __name__ == "__main__":
    main()
