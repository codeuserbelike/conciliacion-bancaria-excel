"""Generador reproducible de datos sintéticos para conciliación bancaria.

Crea dos archivos mensuales (~3,000 registros cada uno) para una empresa ficticia
(Comercializadora Caribe S.A.S.) con discrepancias contables y bancarias realistas:
- Coincidencias exactas (~91%)
- Diferencias de fecha / partidas en tránsito de 1 a 3 días (~3%)
- Diferencias de monto por comisiones o retenciones (~2%)
- Cargos duplicados en el extracto bancario (~1%)
- Movimientos faltantes en libro contable / comisiones bancarias (~1.5%)
- Movimientos faltantes en extracto bancario / cheques sin cobrar (~1.5%)
"""

from __future__ import annotations

from datetime import date, timedelta
from pathlib import Path

import numpy as np
import pandas as pd

from src.config import (
    BANK_CSV_PATH,
    ERP_CSV_PATH,
    N_BASE_TRANSACTIONS,
    PERIOD_MONTH,
    PERIOD_YEAR,
    SEED,
    ensure_directories,
)

TERCEROS_INGRESO = [
    "Almacenes Costa Norte S.A.S.",
    "Supermercados La Bahía Ltda.",
    "Distribuidora del Sinú S.A.S.",
    "Comercial El Faro S.A.",
    "Inversiones Cartagena Plaza S.A.S.",
    "Ferretería Bocagrande Ltda.",
    "Mayorista Barranquilla S.A.S.",
    "Tiendas Caribe Express S.A.S.",
]

TERCEROS_EGRESO = [
    "Logística Bolívar S.A.S.",
    "Importadora Andina de Insumos S.A.",
    "Transportes Terrestres del Norte Ltda.",
    "Servicios Públicos del Caribe S.A. E.S.P.",
    "Papelería y Suministros La Heroica",
    "Tecnología Empresarial del Litoral S.A.S.",
    "Aseguradora Nacional de Carga S.A.",
    "Empaques y Embalajes del Atlántico Ltda.",
]

CONCEPTOS_INGRESO = [
    ("Recaudo factura venta mayorista", "130505 - Clientes Nacionales"),
    ("Pago cliente transferencia PSE", "130505 - Clientes Nacionales"),
    ("Abono cartera comercial", "130505 - Clientes Nacionales"),
    ("Anticipo pedido mercancía", "280505 - Anticipos de Clientes"),
]

CONCEPTOS_EGRESO = [
    ("Pago factura proveedor mercancía", "220505 - Proveedores Nacionales"),
    ("Pago flete y transporte regional", "513550 - Transporte y Fletes"),
    ("Pago servicios públicos bodega", "513530 - Servicios Públicos"),
    ("Pago póliza y seguros operativos", "513025 - Seguros Generales"),
    ("Compra insumos administrativos", "519530 - Útiles y Papelería"),
]

CONCEPTOS_BANCO_NO_ERP = [
    ("COMISION MANEJO CUENTA EMPRESARIAL", "Débito Automático", 28500, 65000),
    ("IMPUESTO GMF 4X1000 LIQUIDADO", "Débito Automático", 12000, 145000),
    ("CUOTA PORTAL TRANSACCIONAL PYME", "Débito Automático", 35000, 89000),
    ("COMISION TRANSFERENCIA ACH EXTERNA", "Transferencia ACH", 7500, 18500),
]

CANALES = [
    "Transferencia ACH",
    "PSE",
    "Transferencia Interna",
    "Cheque",
    "Débito Automático",
    "Corresponsal",
]


def _random_amount_cop(rng: np.random.Generator, tipo: str) -> float:
    """Genera un monto comercial realista en COP redondeado a centenas."""
    if tipo == "ingreso":
        raw = float(rng.lognormal(mean=14.1, sigma=0.75))
    else:
        raw = float(rng.lognormal(mean=13.9, sigma=0.80))
    clamped = min(max(raw, 45_000.0), 18_500_000.0)
    return float(round(clamped / 100.0) * 100.0)


def generate_synthetic_ledgers(
    n_base: int = N_BASE_TRANSACTIONS,
    seed: int = SEED,
    erp_path: Path | None = ERP_CSV_PATH,
    bank_path: Path | None = BANK_CSV_PATH,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Genera los DataFrames del libro contable y del extracto bancario.

    Si se pasan rutas de salida, guarda ambos archivos en formato CSV UTF-8.
    """
    rng = np.random.default_rng(seed)

    # Conteo por escenario sobre la base de transacciones
    n_timing = int(round(n_base * 0.030))
    n_amount = int(round(n_base * 0.020))
    n_duplicate = int(round(n_base * 0.010))
    n_missing_erp = int(round(n_base * 0.015))
    n_missing_bank = int(round(n_base * 0.015))
    n_exact = n_base - (n_timing + n_amount + n_duplicate + n_missing_erp + n_missing_bank)

    scenarios = (
        ["exact"] * n_exact
        + ["timing"] * n_timing
        + ["amount"] * n_amount
        + ["duplicate"] * n_duplicate
        + ["missing_erp"] * n_missing_erp
        + ["missing_bank"] * n_missing_bank
    )
    rng.shuffle(scenarios)

    start_date = date(PERIOD_YEAR, PERIOD_MONTH, 1)
    erp_rows: list[dict] = []
    bank_rows: list[dict] = []

    erp_seq = 1
    bank_seq = 1

    for idx, scenario in enumerate(scenarios, start=1):
        day_offset = int(rng.integers(0, 31))
        tx_date = start_date + timedelta(days=day_offset)
        ref = f"REF-202603-{idx:05d}"

        if scenario == "missing_erp":
            # Cargo bancario no registrado aún en el ERP (ej. comisiones o GMF)
            desc, canal, low, high = CONCEPTOS_BANCO_NO_ERP[
                int(rng.integers(0, len(CONCEPTOS_BANCO_NO_ERP)))
            ]
            monto = float(round(rng.uniform(low, high) / 100.0) * 100.0)
            bank_rows.append(
                {
                    "mov_id": f"BNK-{bank_seq:05d}",
                    "fecha_valor": tx_date.isoformat(),
                    "referencia": f"REF-BCO-{idx:05d}",
                    "descripcion": desc,
                    "tipo": "egreso",
                    "monto_cop": monto,
                    "canal": canal,
                }
            )
            bank_seq += 1
            continue

        # Transacción comercial normal (52% ingresos, 48% egresos)
        tipo = "ingreso" if rng.random() < 0.52 else "egreso"
        monto = _random_amount_cop(rng, tipo)

        if tipo == "ingreso":
            tercero = TERCEROS_INGRESO[int(rng.integers(0, len(TERCEROS_INGRESO)))]
            concepto, cuenta = CONCEPTOS_INGRESO[int(rng.integers(0, len(CONCEPTOS_INGRESO)))]
            canal = str(rng.choice(["PSE", "Transferencia ACH", "Transferencia Interna", "Corresponsal"]))
            bank_desc = f"ABONO {canal.upper()} {tercero[:22].upper()}"
        else:
            tercero = TERCEROS_EGRESO[int(rng.integers(0, len(TERCEROS_EGRESO)))]
            concepto, cuenta = CONCEPTOS_EGRESO[int(rng.integers(0, len(CONCEPTOS_EGRESO)))]
            canal = str(rng.choice(["Transferencia ACH", "Cheque", "Transferencia Interna", "Débito Automático"]))
            bank_desc = f"DEBITO {canal.upper()} {tercero[:22].upper()}"

        if scenario == "missing_bank":
            concepto = "Cheque girado pendiente de cobro" if tipo == "egreso" else "Consignación en verificación"

        erp_rows.append(
            {
                "doc_id": f"ERP-{erp_seq:05d}",
                "fecha": tx_date.isoformat(),
                "referencia": ref,
                "tercero": tercero,
                "concepto": concepto,
                "tipo": tipo,
                "monto_cop": monto,
                "cuenta_contable": cuenta,
            }
        )
        erp_seq += 1

        if scenario == "missing_bank":
            # Existe en ERP pero aún no se refleja en el extracto bancario
            continue

        # Simular ruido menor de formato en 5% de las referencias bancarias
        bank_ref = f"  {ref.lower()} " if rng.random() < 0.05 else ref

        if scenario == "exact":
            bank_rows.append(
                {
                    "mov_id": f"BNK-{bank_seq:05d}",
                    "fecha_valor": tx_date.isoformat(),
                    "referencia": bank_ref,
                    "descripcion": bank_desc,
                    "tipo": tipo,
                    "monto_cop": monto,
                    "canal": canal,
                }
            )
            bank_seq += 1

        elif scenario == "timing":
            # Diferencia de fecha entre 1 y 3 días hábiles/calendario
            delay_days = int(rng.integers(1, 4))
            bank_date = tx_date + timedelta(days=delay_days)
            bank_rows.append(
                {
                    "mov_id": f"BNK-{bank_seq:05d}",
                    "fecha_valor": bank_date.isoformat(),
                    "referencia": bank_ref,
                    "descripcion": bank_desc,
                    "tipo": tipo,
                    "monto_cop": monto,
                    "canal": canal,
                }
            )
            bank_seq += 1

        elif scenario == "amount":
            # Diferencia pequeña por comisión descontada o ajuste de redondeo
            delta = float(round(rng.uniform(2_500.0, 45_000.0) / 100.0) * 100.0)
            sign = -1.0 if tipo == "ingreso" else 1.0
            bank_monto = max(1_000.0, monto + sign * delta)
            bank_rows.append(
                {
                    "mov_id": f"BNK-{bank_seq:05d}",
                    "fecha_valor": tx_date.isoformat(),
                    "referencia": bank_ref,
                    "descripcion": f"{bank_desc} (AJUSTE COMISION)",
                    "tipo": tipo,
                    "monto_cop": bank_monto,
                    "canal": canal,
                }
            )
            bank_seq += 1

        elif scenario == "duplicate":
            # Movimiento original + cargo duplicado idéntico en el extracto
            for _ in range(2):
                bank_rows.append(
                    {
                        "mov_id": f"BNK-{bank_seq:05d}",
                        "fecha_valor": tx_date.isoformat(),
                        "referencia": ref,
                        "descripcion": bank_desc,
                        "tipo": tipo,
                        "monto_cop": monto,
                        "canal": canal,
                    }
                )
                bank_seq += 1

    erp_df = pd.DataFrame(erp_rows).sort_values(["fecha", "doc_id"]).reset_index(drop=True)
    bank_df = pd.DataFrame(bank_rows).sort_values(["fecha_valor", "mov_id"]).reset_index(drop=True)

    if erp_path is not None and bank_path is not None:
        ensure_directories()
        erp_path.parent.mkdir(parents=True, exist_ok=True)
        bank_path.parent.mkdir(parents=True, exist_ok=True)
        erp_df.to_csv(erp_path, index=False, encoding="utf-8")
        bank_df.to_csv(bank_path, index=False, encoding="utf-8")

    return erp_df, bank_df


if __name__ == "__main__":
    erp, bank = generate_synthetic_ledgers()
    print(f"Libro contable generado: {len(erp):,} filas -> {ERP_CSV_PATH}")
    print(f"Extracto bancario generado: {len(bank):,} filas -> {BANK_CSV_PATH}")
