"""Motor de conciliación bancaria multipaso con persistencia en SQLite y resumen JSON.

Implementa 5 pasadas secuenciales deterministas:
1. Detección de duplicados exactos en el extracto bancario.
2. Coincidencia exacta (referencia + tipo + monto + fecha).
3. Diferencia de fecha / partidas en tránsito (|fecha_diff| <= TIMING_WINDOW_DAYS).
4. Diferencia de monto (misma referencia + tipo, monto_diff != 0).
5. Partidas no emparejadas (Faltante en extracto bancario / Faltante en libro contable).
"""

from __future__ import annotations

import json
import sqlite3
from pathlib import Path

import pandas as pd

from src.config import (
    AMOUNT_TOLERANCE_COP,
    BANK_CSV_PATH,
    CAT_CONCILIADA,
    CAT_DIF_FECHA,
    CAT_DIF_MONTO,
    CAT_DUPLICADO,
    CAT_FALTANTE_BANCO,
    CAT_FALTANTE_ERP,
    CATEGORIES,
    COMPANY_NAME,
    DB_PATH,
    ERP_CSV_PATH,
    PERIOD_LABEL,
    SUMMARY_JSON_PATH,
    TIMING_WINDOW_DAYS,
    ensure_directories,
)

ACCION_POR_ESTADO = {
    CAT_CONCILIADA: "Sin acción requerida (conciliación exacta)",
    CAT_DIF_FECHA: "Monitorear partida en tránsito al cierre del período",
    CAT_DIF_MONTO: "Verificar comisión bancaria o ajuste de retención con tesorería",
    CAT_DUPLICADO: "Escalar al banco para reversión de cargo duplicado",
    CAT_FALTANTE_BANCO: "Confirmar cobro de cheque o estado de transferencia programada",
    CAT_FALTANTE_ERP: "Registrar nota débito / comisión bancaria en el ERP contable",
}


def normalize_ledgers(
    erp_df: pd.DataFrame, bank_df: pd.DataFrame
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Limpia y estandariza referencias, tipos, fechas y montos en ambos libros."""
    erp = erp_df.copy()
    bank = bank_df.copy()

    erp["referencia_norm"] = erp["referencia"].astype(str).str.strip().str.upper()
    erp["tipo_norm"] = erp["tipo"].astype(str).str.strip().str.lower()
    erp["fecha_dt"] = pd.to_datetime(erp["fecha"], errors="coerce")
    erp["monto_cop"] = pd.to_numeric(erp["monto_cop"], errors="coerce").fillna(0.0).round(2)

    bank["referencia_norm"] = bank["referencia"].astype(str).str.strip().str.upper()
    bank["tipo_norm"] = bank["tipo"].astype(str).str.strip().str.lower()
    bank["fecha_dt"] = pd.to_datetime(bank["fecha_valor"], errors="coerce")
    bank["monto_cop"] = pd.to_numeric(bank["monto_cop"], errors="coerce").fillna(0.0).round(2)

    return erp, bank


def reconcile_ledgers(
    erp_df: pd.DataFrame,
    bank_df: pd.DataFrame,
    timing_window_days: int = TIMING_WINDOW_DAYS,
    amount_tolerance: float = AMOUNT_TOLERANCE_COP,
) -> pd.DataFrame:
    """Ejecuta el motor de conciliación de 5 pasadas y retorna el detalle consolidado."""
    erp, bank = normalize_ledgers(erp_df, bank_df)

    records: list[dict] = []

    # ------------------------------------------------------------------
    # Pasada 1: Detectar duplicados exactos en el extracto bancario
    # ------------------------------------------------------------------
    dup_mask = bank.duplicated(
        subset=["referencia_norm", "tipo_norm", "monto_cop", "fecha_dt"],
        keep="first",
    )
    bank_dups = bank[dup_mask]
    bank_active = bank[~dup_mask].copy()

    for _, b_row in bank_dups.iterrows():
        monto_b = float(b_row["monto_cop"])
        records.append(
            {
                "referencia": b_row["referencia_norm"],
                "tipo": b_row["tipo_norm"],
                "doc_id": "",
                "mov_id": str(b_row["mov_id"]),
                "fecha_erp": "",
                "fecha_banco": b_row["fecha_dt"].strftime("%Y-%m-%d") if pd.notna(b_row["fecha_dt"]) else "",
                "dias_diferencia": 0,
                "monto_erp": 0.0,
                "monto_banco": monto_b,
                "diferencia_cop": round(0.0 - monto_b, 2),
                "abs_diferencia_cop": round(abs(monto_b), 2),
                "estado": CAT_DUPLICADO,
                "tercero_descripcion": str(b_row["descripcion"]),
                "canal_cuenta": str(b_row["canal"]),
                "accion_sugerida": ACCION_POR_ESTADO[CAT_DUPLICADO],
            }
        )

    # Conjuntos de índices disponibles para emparejamiento 1-a-1
    erp_unmatched = set(erp.index.tolist())
    bank_unmatched = set(bank_active.index.tolist())

    # Índice rápido por (referencia_norm, tipo_norm) para los movimientos bancarios activos
    bank_by_key: dict[tuple[str, str], list[int]] = {}
    for b_idx, b_row in bank_active.iterrows():
        key = (b_row["referencia_norm"], b_row["tipo_norm"])
        bank_by_key.setdefault(key, []).append(b_idx)

    def _pop_best_bank_match(
        key: tuple[str, str], predicate
    ) -> int | None:
        candidates = bank_by_key.get(key, [])
        for b_idx in candidates:
            if b_idx in bank_unmatched and predicate(bank_active.loc[b_idx]):
                return b_idx
        return None

    def _append_pair(e_row: pd.Series, b_row: pd.Series, estado: str) -> None:
        monto_e = float(e_row["monto_cop"])
        monto_b = float(b_row["monto_cop"])
        diff = round(monto_e - monto_b, 2)
        days_diff = (
            int((b_row["fecha_dt"] - e_row["fecha_dt"]).days)
            if pd.notna(e_row["fecha_dt"]) and pd.notna(b_row["fecha_dt"])
            else 0
        )
        records.append(
            {
                "referencia": e_row["referencia_norm"],
                "tipo": e_row["tipo_norm"],
                "doc_id": str(e_row["doc_id"]),
                "mov_id": str(b_row["mov_id"]),
                "fecha_erp": e_row["fecha_dt"].strftime("%Y-%m-%d") if pd.notna(e_row["fecha_dt"]) else "",
                "fecha_banco": b_row["fecha_dt"].strftime("%Y-%m-%d") if pd.notna(b_row["fecha_dt"]) else "",
                "dias_diferencia": days_diff,
                "monto_erp": monto_e,
                "monto_banco": monto_b,
                "diferencia_cop": diff,
                "abs_diferencia_cop": round(abs(diff), 2),
                "estado": estado,
                "tercero_descripcion": str(e_row["tercero"]),
                "canal_cuenta": str(b_row["canal"]),
                "accion_sugerida": ACCION_POR_ESTADO[estado],
            }
        )

    # ------------------------------------------------------------------
    # Pasada 2: Coincidencia exacta (referencia + tipo + monto + fecha)
    # ------------------------------------------------------------------
    for e_idx in list(erp_unmatched):
        e_row = erp.loc[e_idx]
        key = (e_row["referencia_norm"], e_row["tipo_norm"])
        b_idx = _pop_best_bank_match(
            key,
            lambda b: abs(float(e_row["monto_cop"]) - float(b["monto_cop"])) <= amount_tolerance
            and e_row["fecha_dt"] == b["fecha_dt"],
        )
        if b_idx is not None:
            _append_pair(e_row, bank_active.loc[b_idx], CAT_CONCILIADA)
            erp_unmatched.remove(e_idx)
            bank_unmatched.remove(b_idx)

    # ------------------------------------------------------------------
    # Pasada 3: Diferencia de fecha / tránsito (|fecha_diff| <= ventana)
    # ------------------------------------------------------------------
    for e_idx in list(erp_unmatched):
        e_row = erp.loc[e_idx]
        key = (e_row["referencia_norm"], e_row["tipo_norm"])
        b_idx = _pop_best_bank_match(
            key,
            lambda b: abs(float(e_row["monto_cop"]) - float(b["monto_cop"])) <= amount_tolerance
            and abs(int((b["fecha_dt"] - e_row["fecha_dt"]).days)) <= timing_window_days,
        )
        if b_idx is not None:
            _append_pair(e_row, bank_active.loc[b_idx], CAT_DIF_FECHA)
            erp_unmatched.remove(e_idx)
            bank_unmatched.remove(b_idx)

    # ------------------------------------------------------------------
    # Pasada 4: Diferencia de monto (misma referencia + tipo, monto !=)
    # ------------------------------------------------------------------
    for e_idx in list(erp_unmatched):
        e_row = erp.loc[e_idx]
        key = (e_row["referencia_norm"], e_row["tipo_norm"])
        b_idx = _pop_best_bank_match(
            key,
            lambda b: abs(float(e_row["monto_cop"]) - float(b["monto_cop"])) > amount_tolerance,
        )
        if b_idx is not None:
            _append_pair(e_row, bank_active.loc[b_idx], CAT_DIF_MONTO)
            erp_unmatched.remove(e_idx)
            bank_unmatched.remove(b_idx)

    # ------------------------------------------------------------------
    # Pasada 5: Partidas sin emparejar (faltantes en banco o en ERP)
    # ------------------------------------------------------------------
    for e_idx in sorted(erp_unmatched):
        e_row = erp.loc[e_idx]
        monto_e = float(e_row["monto_cop"])
        records.append(
            {
                "referencia": e_row["referencia_norm"],
                "tipo": e_row["tipo_norm"],
                "doc_id": str(e_row["doc_id"]),
                "mov_id": "",
                "fecha_erp": e_row["fecha_dt"].strftime("%Y-%m-%d") if pd.notna(e_row["fecha_dt"]) else "",
                "fecha_banco": "",
                "dias_diferencia": 0,
                "monto_erp": monto_e,
                "monto_banco": 0.0,
                "diferencia_cop": round(monto_e, 2),
                "abs_diferencia_cop": round(abs(monto_e), 2),
                "estado": CAT_FALTANTE_BANCO,
                "tercero_descripcion": str(e_row["tercero"]),
                "canal_cuenta": str(e_row["cuenta_contable"]),
                "accion_sugerida": ACCION_POR_ESTADO[CAT_FALTANTE_BANCO],
            }
        )

    for b_idx in sorted(bank_unmatched):
        b_row = bank_active.loc[b_idx]
        monto_b = float(b_row["monto_cop"])
        records.append(
            {
                "referencia": b_row["referencia_norm"],
                "tipo": b_row["tipo_norm"],
                "doc_id": "",
                "mov_id": str(b_row["mov_id"]),
                "fecha_erp": "",
                "fecha_banco": b_row["fecha_dt"].strftime("%Y-%m-%d") if pd.notna(b_row["fecha_dt"]) else "",
                "dias_diferencia": 0,
                "monto_erp": 0.0,
                "monto_banco": monto_b,
                "diferencia_cop": round(0.0 - monto_b, 2),
                "abs_diferencia_cop": round(abs(monto_b), 2),
                "estado": CAT_FALTANTE_ERP,
                "tercero_descripcion": str(b_row["descripcion"]),
                "canal_cuenta": str(b_row["canal"]),
                "accion_sugerida": ACCION_POR_ESTADO[CAT_FALTANTE_ERP],
            }
        )

    detail_df = pd.DataFrame(records)
    if not detail_df.empty:
        detail_df = detail_df.sort_values(
            ["fecha_erp", "fecha_banco", "referencia"], ascending=[True, True, True]
        ).reset_index(drop=True)
        detail_df.insert(
            0,
            "conciliacion_id",
            [f"REC-{i:05d}" for i in range(1, len(detail_df) + 1)],
        )

    return detail_df


def build_summary(
    detail_df: pd.DataFrame, erp_df: pd.DataFrame, bank_df: pd.DataFrame
) -> dict:
    """Construye el diccionario de KPIs ejecutivos y desglose por categoría."""
    total_items = int(len(detail_df))
    total_erp = round(float(detail_df["monto_erp"].sum()), 2)
    total_bank = round(float(detail_df["monto_banco"].sum()), 2)
    net_diff = round(float(detail_df["diferencia_cop"].sum()), 2)
    abs_diff = round(float(detail_df["abs_diferencia_cop"].sum()), 2)

    by_status: dict[str, dict] = {}
    for cat in CATEGORIES:
        subset = detail_df[detail_df["estado"] == cat]
        count = int(len(subset))
        by_status[cat] = {
            "cantidad": count,
            "porcentaje": round((count / total_items * 100.0) if total_items else 0.0, 2),
            "monto_erp_cop": round(float(subset["monto_erp"].sum()), 2),
            "monto_banco_cop": round(float(subset["monto_banco"].sum()), 2),
            "diferencia_neta_cop": round(float(subset["diferencia_cop"].sum()), 2),
            "diferencia_absoluta_cop": round(float(subset["abs_diferencia_cop"].sum()), 2),
        }

    conciliadas = by_status[CAT_CONCILIADA]["cantidad"]
    transito = by_status[CAT_DIF_FECHA]["cantidad"]
    abiertas = total_items - conciliadas

    return {
        "empresa": COMPANY_NAME,
        "periodo": PERIOD_LABEL,
        "total_registros_erp": int(len(erp_df)),
        "total_registros_banco": int(len(bank_df)),
        "total_partidas_conciliacion": total_items,
        "partidas_conciliadas": conciliadas,
        "partidas_abiertas": abiertas,
        "tasa_conciliacion_exacta_pct": round((conciliadas / total_items * 100.0) if total_items else 0.0, 2),
        "tasa_conciliacion_operativa_pct": round(
            ((conciliadas + transito) / total_items * 100.0) if total_items else 0.0, 2
        ),
        "total_monto_erp_cop": total_erp,
        "total_monto_banco_cop": total_bank,
        "diferencia_neta_cop": net_diff,
        "diferencia_absoluta_total_cop": abs_diff,
        "por_estado": by_status,
    }


def persist_results(
    detail_df: pd.DataFrame,
    summary: dict,
    db_path: Path = DB_PATH,
    json_path: Path = SUMMARY_JSON_PATH,
) -> None:
    """Guarda la pista de auditoría en SQLite y el resumen ejecutivo en JSON."""
    db_path.parent.mkdir(parents=True, exist_ok=True)
    json_path.parent.mkdir(parents=True, exist_ok=True)

    with sqlite3.connect(db_path) as conn:
        detail_df.to_sql("conciliacion_detalle", conn, if_exists="replace", index=False)

        summary_rows = [
            {
                "estado": cat,
                "cantidad": vals["cantidad"],
                "porcentaje": vals["porcentaje"],
                "monto_erp_cop": vals["monto_erp_cop"],
                "monto_banco_cop": vals["monto_banco_cop"],
                "diferencia_neta_cop": vals["diferencia_neta_cop"],
                "diferencia_absoluta_cop": vals["diferencia_absoluta_cop"],
            }
            for cat, vals in summary["por_estado"].items()
        ]
        pd.DataFrame(summary_rows).to_sql(
            "conciliacion_resumen", conn, if_exists="replace", index=False
        )

    with json_path.open("w", encoding="utf-8") as fp:
        json.dump(summary, fp, ensure_ascii=False, indent=2)


def run_reconciliation(
    erp_path: Path = ERP_CSV_PATH,
    bank_path: Path = BANK_CSV_PATH,
    db_path: Path = DB_PATH,
    json_path: Path = SUMMARY_JSON_PATH,
) -> tuple[pd.DataFrame, dict]:
    """Carga los CSV, concilia ambos libros y persiste los resultados."""
    ensure_directories()
    erp_df = pd.read_csv(erp_path, encoding="utf-8")
    bank_df = pd.read_csv(bank_path, encoding="utf-8")

    detail_df = reconcile_ledgers(erp_df, bank_df)
    summary = build_summary(detail_df, erp_df, bank_df)
    persist_results(detail_df, summary, db_path=db_path, json_path=json_path)
    return detail_df, summary


if __name__ == "__main__":
    detail, res = run_reconciliation()
    print(f"Conciliación completada: {len(detail):,} partidas.")
    print(f"Tasa exacta: {res['tasa_conciliacion_exacta_pct']}% | Partidas abiertas: {res['partidas_abiertas']}")
