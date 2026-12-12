"""Generador de gráficos ejecutivos PNG para documentación y presentación."""

from __future__ import annotations

from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import pandas as pd

from src.config import (
    CAT_CONCILIADA,
    CAT_DIF_FECHA,
    CAT_DIF_MONTO,
    CAT_DUPLICADO,
    CAT_FALTANTE_BANCO,
    CAT_FALTANTE_ERP,
    COMPANY_NAME,
    DOCS_IMG_DIR,
    PERIOD_LABEL,
    ensure_directories,
)

PALETTE = {
    CAT_CONCILIADA: "#1B7A43",
    CAT_DIF_FECHA: "#E0A800",
    CAT_DIF_MONTO: "#D9534F",
    CAT_DUPLICADO: "#A93226",
    CAT_FALTANTE_BANCO: "#E67E22",
    CAT_FALTANTE_ERP: "#8E44AD",
}


def _cop_millions_formatter(x: float, _pos: int) -> str:
    return f"${x / 1_000_000:,.0f}M"


def generate_charts(
    detail_df: pd.DataFrame,
    summary: dict,
    out_dir: Path = DOCS_IMG_DIR,
) -> list[Path]:
    """Genera los 3 gráficos PNG en docs/img/ y retorna sus rutas."""
    ensure_directories()
    out_dir.mkdir(parents=True, exist_ok=True)
    plt.rcParams.update(
        {
            "font.family": "DejaVu Sans",
            "axes.edgecolor": "#CCCCCC",
            "axes.linewidth": 0.8,
            "figure.facecolor": "white",
            "axes.facecolor": "white",
        }
    )

    saved: list[Path] = []

    # ------------------------------------------------------------------
    # Gráfico 1: Distribución de partidas por estado de conciliación
    # ------------------------------------------------------------------
    status_items = summary["por_estado"]
    labels = list(status_items.keys())
    counts = [status_items[k]["cantidad"] for k in labels]
    pcts = [status_items[k]["porcentaje"] for k in labels]
    colors = [PALETTE[k] for k in labels]

    fig, ax = plt.subplots(figsize=(10, 5.2), dpi=150)
    bars = ax.barh(labels[::-1], counts[::-1], color=colors[::-1], height=0.62)
    ax.set_title(
        f"Distribución de Partidas por Estado de Conciliación — {COMPANY_NAME} ({PERIOD_LABEL})",
        fontsize=12,
        fontweight="bold",
        pad=14,
        color="#1B365D",
    )
    ax.set_xlabel("Número de partidas", fontsize=10, color="#333333")
    ax.grid(axis="x", linestyle="--", alpha=0.4)
    ax.set_axisbelow(True)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    max_count = max(counts) if counts else 1
    ax.set_xlim(0, max_count * 1.18)
    for bar, cnt, pct in zip(bars, counts[::-1], pcts[::-1]):
        ax.text(
            bar.get_width() + max_count * 0.015,
            bar.get_y() + bar.get_height() / 2,
            f"{cnt:,} ({pct:.1f}%)",
            va="center",
            fontsize=9.5,
            fontweight="bold",
            color="#222222",
        )

    fig.tight_layout()
    p1 = out_dir / "01_estado_conciliacion.png"
    fig.savefig(p1, bbox_inches="tight")
    plt.close(fig)
    saved.append(p1)

    # ------------------------------------------------------------------
    # Gráfico 2: Impacto económico absoluto (COP) de discrepancias abiertas
    # ------------------------------------------------------------------
    disc_labels = [k for k in labels if k != CAT_CONCILIADA]
    disc_amounts = [status_items[k]["diferencia_absoluta_cop"] for k in disc_labels]
    disc_colors = [PALETTE[k] for k in disc_labels]

    # Ordenar de mayor a menor impacto económico
    ordered = sorted(
        zip(disc_labels, disc_amounts, disc_colors),
        key=lambda item: item[1],
        reverse=True,
    )
    o_labels, o_amounts, o_colors = zip(*ordered)

    fig, ax = plt.subplots(figsize=(10, 5.0), dpi=150)
    bars = ax.barh(o_labels[::-1], o_amounts[::-1], color=o_colors[::-1], height=0.58)
    ax.set_title(
        f"Impacto Económico Absoluto por Tipo de Discrepancia (COP) — {PERIOD_LABEL}",
        fontsize=12,
        fontweight="bold",
        pad=14,
        color="#1B365D",
    )
    ax.set_xlabel("Diferencia absoluta acumulada (Millones COP)", fontsize=10, color="#333333")
    ax.xaxis.set_major_formatter(mtick.FuncFormatter(_cop_millions_formatter))
    ax.grid(axis="x", linestyle="--", alpha=0.4)
    ax.set_axisbelow(True)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    max_amt = max(o_amounts) if max(o_amounts) > 0 else 1
    ax.set_xlim(0, max_amt * 1.24)
    for bar, amt in zip(bars, o_amounts[::-1]):
        ax.text(
            bar.get_width() + max_amt * 0.015,
            bar.get_y() + bar.get_height() / 2,
            f"${amt:,.0f}",
            va="center",
            fontsize=9.5,
            fontweight="bold",
            color="#222222",
        )

    fig.tight_layout()
    p2 = out_dir / "02_discrepancias_monto.png"
    fig.savefig(p2, bbox_inches="tight")
    plt.close(fig)
    saved.append(p2)

    # ------------------------------------------------------------------
    # Gráfico 3: Flujo diario comparado (Libro Contable ERP vs Extracto Bancario)
    # ------------------------------------------------------------------
    erp_daily = (
        detail_df[detail_df["fecha_erp"] != ""]
        .groupby("fecha_erp")["monto_erp"]
        .sum()
    )
    bank_daily = (
        detail_df[detail_df["fecha_banco"] != ""]
        .groupby("fecha_banco")["monto_banco"]
        .sum()
    )
    daily = pd.DataFrame({"ERP": erp_daily, "Banco": bank_daily}).fillna(0.0).sort_index()
    # Filtrar al mes principal para lectura limpia
    daily_march = daily[daily.index.str.startswith("2026-03")]
    if daily_march.empty:
        daily_march = daily

    fig, ax = plt.subplots(figsize=(10.5, 4.8), dpi=150)
    x_labels = [d[-2:] for d in daily_march.index]
    ax.plot(
        x_labels,
        daily_march["ERP"],
        marker="o",
        linewidth=2.0,
        markersize=4.5,
        color="#1B365D",
        label="Libro Contable (ERP)",
    )
    ax.plot(
        x_labels,
        daily_march["Banco"],
        marker="s",
        linewidth=1.8,
        linestyle="--",
        markersize=4.2,
        color="#E67E22",
        label="Extracto Bancario",
    )
    ax.fill_between(
        range(len(x_labels)),
        daily_march["ERP"],
        daily_march["Banco"],
        color="#D9534F",
        alpha=0.14,
        label="Brecha diaria (tránsito / diferencias)",
    )
    ax.set_title(
        f"Volumen Diario Comparado: Libro Contable vs. Extracto Bancario ({PERIOD_LABEL})",
        fontsize=12,
        fontweight="bold",
        pad=14,
        color="#1B365D",
    )
    ax.set_xlabel("Día del mes (Marzo 2026)", fontsize=10, color="#333333")
    ax.set_ylabel("Monto operado (Millones COP)", fontsize=10, color="#333333")
    ax.yaxis.set_major_formatter(mtick.FuncFormatter(_cop_millions_formatter))
    ax.grid(True, linestyle="--", alpha=0.35)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(frameon=True, facecolor="white", edgecolor="#DDDDDD", loc="upper right")

    fig.tight_layout()
    p3 = out_dir / "03_flujo_diario_comparado.png"
    fig.savefig(p3, bbox_inches="tight")
    plt.close(fig)
    saved.append(p3)

    return saved
