"""Pruebas unitarias para el sistema de conciliación bancaria automatizada."""

from __future__ import annotations

import pandas as pd
from openpyxl import load_workbook

from src.config import (
    CAT_CONCILIADA,
    CAT_DIF_FECHA,
    CAT_DIF_MONTO,
    CAT_DUPLICADO,
    CAT_FALTANTE_BANCO,
    CAT_FALTANTE_ERP,
    CATEGORIES,
)
from src.excel_report import generate_excel_report
from src.generate_data import generate_synthetic_ledgers
from src.reconcile import build_summary, reconcile_ledgers


def _sample_fixture() -> tuple[pd.DataFrame, pd.DataFrame]:
    """Pequeño fixture determinista que cubre las 6 categorías de conciliación."""
    erp_df = pd.DataFrame(
        [
            # 1. Exacta
            {
                "doc_id": "ERP-001",
                "fecha": "2026-03-05",
                "referencia": "REF-EXACT",
                "tercero": "Cliente A",
                "concepto": "Pago factura",
                "tipo": "ingreso",
                "monto_cop": 1_000_000.0,
                "cuenta_contable": "130505",
            },
            # 2. Diferencia de fecha (+2 días)
            {
                "doc_id": "ERP-002",
                "fecha": "2026-03-10",
                "referencia": "REF-TIME",
                "tercero": "Proveedor B",
                "concepto": "Pago proveedor",
                "tipo": "egreso",
                "monto_cop": 500_000.0,
                "cuenta_contable": "220505",
            },
            # 3. Diferencia de monto (comisión descontada)
            {
                "doc_id": "ERP-003",
                "fecha": "2026-03-12",
                "referencia": "REF-AMT",
                "tercero": "Cliente C",
                "concepto": "Recaudo PSE",
                "tipo": "ingreso",
                "monto_cop": 800_000.0,
                "cuenta_contable": "130505",
            },
            # 4. Duplicado en banco (1 en ERP, 2 idénticos en banco)
            {
                "doc_id": "ERP-004",
                "fecha": "2026-03-15",
                "referencia": "REF-DUP",
                "tercero": "Proveedor D",
                "concepto": "Pago flete",
                "tipo": "egreso",
                "monto_cop": 300_000.0,
                "cuenta_contable": "513550",
            },
            # 5. Faltante en extracto bancario (cheque sin cobrar)
            {
                "doc_id": "ERP-005",
                "fecha": "2026-03-20",
                "referencia": "REF-ONLY-ERP",
                "tercero": "Proveedor E",
                "concepto": "Cheque girado",
                "tipo": "egreso",
                "monto_cop": 250_000.0,
                "cuenta_contable": "220505",
            },
        ]
    )

    bank_df = pd.DataFrame(
        [
            # 1. Exacta (con espacios y minúsculas para validar normalización)
            {
                "mov_id": "BNK-001",
                "fecha_valor": "2026-03-05",
                "referencia": "  ref-exact ",
                "descripcion": "ABONO CLIENTE A",
                "tipo": "ingreso",
                "monto_cop": 1_000_000.0,
                "canal": "PSE",
            },
            # 2. Diferencia de fecha (+2 días)
            {
                "mov_id": "BNK-002",
                "fecha_valor": "2026-03-12",
                "referencia": "REF-TIME",
                "descripcion": "DEBITO PROVEEDOR B",
                "tipo": "egreso",
                "monto_cop": 500_000.0,
                "canal": "Transferencia ACH",
            },
            # 3. Diferencia de monto (-15,000 COP)
            {
                "mov_id": "BNK-003",
                "fecha_valor": "2026-03-12",
                "referencia": "REF-AMT",
                "descripcion": "ABONO CLIENTE C",
                "tipo": "ingreso",
                "monto_cop": 785_000.0,
                "canal": "PSE",
            },
            # 4a. Original que concilia con ERP-004
            {
                "mov_id": "BNK-004",
                "fecha_valor": "2026-03-15",
                "referencia": "REF-DUP",
                "descripcion": "DEBITO PROVEEDOR D",
                "tipo": "egreso",
                "monto_cop": 300_000.0,
                "canal": "Transferencia ACH",
            },
            # 4b. Cargo duplicado exacto en banco
            {
                "mov_id": "BNK-005",
                "fecha_valor": "2026-03-15",
                "referencia": "REF-DUP",
                "descripcion": "DEBITO PROVEEDOR D",
                "tipo": "egreso",
                "monto_cop": 300_000.0,
                "canal": "Transferencia ACH",
            },
            # 6. Faltante en libro contable (comisión bancaria no registrada)
            {
                "mov_id": "BNK-006",
                "fecha_valor": "2026-03-25",
                "referencia": "REF-ONLY-BANK",
                "descripcion": "COMISION MANEJO CUENTA",
                "tipo": "egreso",
                "monto_cop": 45_000.0,
                "canal": "Débito Automático",
            },
        ]
    )
    return erp_df, bank_df


def test_synthetic_data_schema_and_reproducibility() -> None:
    """Verifica columnas esperadas, volumen aproximado y reproducibilidad con SEED."""
    erp1, bank1 = generate_synthetic_ledgers(n_base=400, seed=42, erp_path=None, bank_path=None)
    erp2, bank2 = generate_synthetic_ledgers(n_base=400, seed=42, erp_path=None, bank_path=None)

    expected_erp_cols = [
        "doc_id",
        "fecha",
        "referencia",
        "tercero",
        "concepto",
        "tipo",
        "monto_cop",
        "cuenta_contable",
    ]
    expected_bank_cols = [
        "mov_id",
        "fecha_valor",
        "referencia",
        "descripcion",
        "tipo",
        "monto_cop",
        "canal",
    ]
    assert list(erp1.columns) == expected_erp_cols
    assert list(bank1.columns) == expected_bank_cols
    assert len(erp1) > 350 and len(bank1) > 350
    assert erp1.equals(erp2)
    assert bank1.equals(bank2)


def test_multipass_reconciliation_detects_all_categories() -> None:
    """Valida que las 5 pasadas clasifiquen correctamente cada tipo de discrepancia."""
    erp_df, bank_df = _sample_fixture()
    detail = reconcile_ledgers(erp_df, bank_df)

    counts = detail["estado"].value_counts().to_dict()
    # REF-EXACT + primera ocurrencia de REF-DUP = 2 conciliadas exactas
    assert counts[CAT_CONCILIADA] == 2
    assert counts[CAT_DIF_FECHA] == 1
    assert counts[CAT_DIF_MONTO] == 1
    assert counts[CAT_DUPLICADO] == 1
    assert counts[CAT_FALTANTE_BANCO] == 1
    assert counts[CAT_FALTANTE_ERP] == 1

    # Validar cálculos específicos en diferencia de fecha y monto
    row_time = detail[detail["referencia"] == "REF-TIME"].iloc[0]
    assert row_time["dias_diferencia"] == 2
    assert row_time["diferencia_cop"] == 0.0

    row_amt = detail[detail["referencia"] == "REF-AMT"].iloc[0]
    assert row_amt["diferencia_cop"] == 15_000.0
    assert row_amt["abs_diferencia_cop"] == 15_000.0


def test_summary_totals_consistency() -> None:
    """Confirma que la suma de conteos y montos por estado cuadra con los totales globales."""
    erp_df, bank_df = _sample_fixture()
    detail = reconcile_ledgers(erp_df, bank_df)
    summary = build_summary(detail, erp_df, bank_df)

    assert set(summary["por_estado"].keys()) == set(CATEGORIES)

    sum_counts = sum(v["cantidad"] for v in summary["por_estado"].values())
    sum_erp = round(sum(v["monto_erp_cop"] for v in summary["por_estado"].values()), 2)
    sum_bank = round(sum(v["monto_banco_cop"] for v in summary["por_estado"].values()), 2)
    sum_net = round(sum(v["diferencia_neta_cop"] for v in summary["por_estado"].values()), 2)

    assert sum_counts == summary["total_partidas_conciliacion"] == len(detail)
    assert sum_erp == summary["total_monto_erp_cop"] == round(float(erp_df["monto_cop"].sum()), 2)
    assert sum_bank == summary["total_monto_banco_cop"] == round(float(bank_df["monto_cop"].sum()), 2)
    assert sum_net == summary["diferencia_neta_cop"] == round(sum_erp - sum_bank, 2)


def test_excel_report_sheets_and_live_formulas(tmp_path) -> None:
    """Comprueba las 4 hojas del libro Excel y que las celdas clave usen fórmulas reales ('=')."""
    erp_df, bank_df = _sample_fixture()
    detail = reconcile_ledgers(erp_df, bank_df)
    out_xlsx = tmp_path / "test_reporte.xlsx"

    generate_excel_report(detail, output_path=out_xlsx)
    assert out_xlsx.exists()

    wb = load_workbook(out_xlsx, data_only=False)
    assert wb.sheetnames == [
        "Resumen_Ejecutivo",
        "Detalle_Conciliacion",
        "Partidas_Abiertas",
        "Guia_Macro_VBA",
    ]

    ws_res = wb["Resumen_Ejecutivo"]
    assert str(ws_res["B11"].value).startswith("=COUNTIF(")
    assert str(ws_res["D11"].value).startswith("=SUMIF(")
    assert str(ws_res["B17"].value) == "=SUM(B11:B16)"
    assert str(ws_res["B5"].value).startswith("=IF(")
    assert len(ws_res._charts) >= 1

    ws_det = wb["Detalle_Conciliacion"]
    assert str(ws_det["I2"].value) == "=G2-H2"
    assert str(ws_det["J2"].value) == "=ABS(I2)"
    assert ws_det.freeze_panes == "A2"

    ws_open = wb["Partidas_Abiertas"]
    assert str(ws_open["A2"].value).startswith("=IF(")
    assert str(ws_open["I2"].value) == "=G2-H2"
    assert str(ws_open["J2"].value) == "=ABS(I2)"


def test_open_items_excludes_conciliada_and_sorts_by_materiality(tmp_path) -> None:
    """Verifica que Partidas_Abiertas excluya conciliadas y ordene por monto absoluto descendente."""
    erp_df, bank_df = _sample_fixture()
    detail = reconcile_ledgers(erp_df, bank_df)
    out_xlsx = tmp_path / "test_open.xlsx"
    generate_excel_report(detail, output_path=out_xlsx)

    wb = load_workbook(out_xlsx, data_only=False)
    ws_open = wb["Partidas_Abiertas"]

    # En el fixture hay 7 partidas totales y 2 conciliadas -> 5 partidas abiertas (filas 2..6)
    open_states = [ws_open.cell(row=r, column=11).value for r in range(2, ws_open.max_row + 1)]
    assert len(open_states) == 5
    assert CAT_CONCILIADA not in open_states
    # La partida de mayor impacto absoluto en el fixture es el duplicado de 300,000 COP
    assert ws_open.cell(row=2, column=11).value == CAT_DUPLICADO
