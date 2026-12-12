"""Generador del libro de Excel ejecutivo con fórmulas dinámicas reales en openpyxl.

Estructura del libro `output/reporte_conciliacion_bancaria.xlsx`:
- Hoja 1 `Resumen_Ejecutivo`: Tarjetas KPI y tabla resumen con fórmulas dinámicas
  `COUNTIF`, `SUMIF`, `SUM`, `%` y gráficos nativos `BarChart` de openpyxl.
- Hoja 2 `Detalle_Conciliacion`: Detalle línea por línea con fórmulas en vivo
  (`=G2-H2` para Diferencia_COP y `=ABS(I2)` para Abs_Diferencia), autofiltro,
  paneles inmovilizados, formato moneda COP y formato condicional por estado.
- Hoja 3 `Partidas_Abiertas`: Lista accionable de todas las discrepancias ordenadas
  por impacto económico absoluto con prioridad sugerida.
- Hoja 4 `Guia_Macro_VBA`: Guía práctica para adjuntar una macro VBA de actualización
  en 1 clic cuando el reporte se opera desde Excel de escritorio.
"""

from __future__ import annotations

from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from src.config import (
    CAT_CONCILIADA,
    CAT_DIF_FECHA,
    CAT_DIF_MONTO,
    CAT_DUPLICADO,
    CAT_FALTANTE_BANCO,
    CAT_FALTANTE_ERP,
    CATEGORIES,
    COMPANY_NAME,
    EXCEL_REPORT_PATH,
    PERIOD_LABEL,
    ensure_directories,
)

# Paleta ejecutiva sobria
NAVY = "1B365D"
SLATE = "2C4D75"
LIGHT_BG = "F4F7FA"
BORDER_COLOR = "D0D7DE"
GREEN_FILL = "D4EDDA"
GREEN_TEXT = "155724"
YELLOW_FILL = "FFF3CD"
YELLOW_TEXT = "856404"
RED_FILL = "F8D7DA"
RED_TEXT = "721C24"

COP_FORMAT = '$#,##0;-$#,##0;"-"'
PCT_FORMAT = "0.00%"
INT_FORMAT = "#,##0"

THIN_SIDE = Side(style="thin", color=BORDER_COLOR)
CELL_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)


def _auto_fit_columns(ws, min_width: int = 12, max_width: int = 42) -> None:
    """Ajusta el ancho de columnas según el contenido visible."""
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        max_len = 0
        for cell in col:
            val = cell.value
            if val is None:
                continue
            text = str(val)
            if text.startswith("="):
                # Estimación razonable para celdas con fórmula
                max_len = max(max_len, 16)
            else:
                max_len = max(max_len, len(text))
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, min_width), max_width)


def _apply_status_conditional_formatting(ws, status_col: str, last_row: int) -> None:
    """Aplica formato condicional (verde/amarillo/rojo) a la columna de Estado."""
    if last_row < 2:
        return
    cell_range = f"{status_col}2:{status_col}{last_row}"

    green_rule = CellIsRule(
        operator="equal",
        formula=[f'"{CAT_CONCILIADA}"'],
        fill=PatternFill(start_color=GREEN_FILL, end_color=GREEN_FILL, fill_type="solid"),
        font=Font(color=GREEN_TEXT, bold=True),
    )
    yellow_rule = CellIsRule(
        operator="equal",
        formula=[f'"{CAT_DIF_FECHA}"'],
        fill=PatternFill(start_color=YELLOW_FILL, end_color=YELLOW_FILL, fill_type="solid"),
        font=Font(color=YELLOW_TEXT, bold=True),
    )
    red_states = [CAT_DIF_MONTO, CAT_DUPLICADO, CAT_FALTANTE_BANCO, CAT_FALTANTE_ERP]

    ws.conditional_formatting.add(cell_range, green_rule)
    ws.conditional_formatting.add(cell_range, yellow_rule)

    for state in red_states:
        red_rule = CellIsRule(
            operator="equal",
            formula=[f'"{state}"'],
            fill=PatternFill(start_color=RED_FILL, end_color=RED_FILL, fill_type="solid"),
            font=Font(color=RED_TEXT, bold=True),
        )
        ws.conditional_formatting.add(cell_range, red_rule)


def _build_detail_sheet(wb: Workbook, detail_df: pd.DataFrame) -> int:
    """Construye la hoja `Detalle_Conciliacion` con fórmulas vivas `=G2-H2` y `=ABS(I2)`."""
    ws = wb.create_sheet(title="Detalle_Conciliacion")
    headers = [
        "ID_Conciliacion",
        "Referencia",
        "Tipo",
        "Doc_ERP",
        "Mov_Banco",
        "Fecha_ERP",
        "Monto_ERP_COP",
        "Monto_Banco_COP",
        "Diferencia_COP",
        "Abs_Diferencia_COP",
        "Fecha_Banco",
        "Dias_Diferencia",
        "Estado",
        "Tercero_Descripcion",
        "Accion_Sugerida",
    ]
    ws.append(headers)

    header_fill = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = CELL_BORDER
    ws.row_dimensions[1].height = 24

    for row_idx, row in enumerate(detail_df.itertuples(index=False), start=2):
        ws.cell(row=row_idx, column=1, value=row.conciliacion_id)
        ws.cell(row=row_idx, column=2, value=row.referencia)
        ws.cell(row=row_idx, column=3, value=row.tipo)
        ws.cell(row=row_idx, column=4, value=row.doc_id)
        ws.cell(row=row_idx, column=5, value=row.mov_id)
        ws.cell(row=row_idx, column=6, value=row.fecha_erp)

        c_erp = ws.cell(row=row_idx, column=7, value=float(row.monto_erp))
        c_bank = ws.cell(row=row_idx, column=8, value=float(row.monto_banco))
        # Fórmulas dinámicas reales de Excel
        c_diff = ws.cell(row=row_idx, column=9, value=f"=G{row_idx}-H{row_idx}")
        c_abs = ws.cell(row=row_idx, column=10, value=f"=ABS(I{row_idx})")

        for money_cell in (c_erp, c_bank, c_diff, c_abs):
            money_cell.number_format = COP_FORMAT

        ws.cell(row=row_idx, column=11, value=row.fecha_banco)
        c_days = ws.cell(row=row_idx, column=12, value=int(row.dias_diferencia))
        c_days.alignment = Alignment(horizontal="center")

        ws.cell(row=row_idx, column=13, value=row.estado)
        ws.cell(row=row_idx, column=14, value=row.tercero_descripcion)
        ws.cell(row=row_idx, column=15, value=row.accion_sugerida)

    last_row = max(2, len(detail_df) + 1)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:O{last_row}"
    _apply_status_conditional_formatting(ws, "M", last_row)
    _auto_fit_columns(ws)
    return last_row


def _build_executive_summary_sheet(wb: Workbook, detail_last_row: int) -> None:
    """Construye la hoja `Resumen_Ejecutivo` con fórmulas COUNTIF/SUMIF/SUM y BarChart."""
    ws = wb.active
    ws.title = "Resumen_Ejecutivo"
    ws.views.sheetView[0].showGridLines = True

    # Título y subtítulo
    ws.merge_cells("A1:G1")
    ws["A1"] = f"REPORTE EJECUTIVO DE CONCILIACIÓN BANCARIA — {COMPANY_NAME.upper()}"
    ws["A1"].font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    ws["A1"].fill = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 30

    ws.merge_cells("A2:G2")
    ws["A2"] = (
        f"Período: {PERIOD_LABEL}  |  Todas las métricas se calculan dinámicamente "
        "mediante fórmulas COUNTIF / SUMIF / SUM sobre Detalle_Conciliacion"
    )
    ws["A2"].font = Font(name="Calibri", size=10, italic=True, color="333333")
    ws["A2"].fill = PatternFill(start_color=LIGHT_BG, end_color=LIGHT_BG, fill_type="solid")
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20

    # Tarjetas KPI (Filas 4 a 6)
    kpi_defs = [
        ("A", "Total Partidas", "=B17", INT_FORMAT),
        ("B", "Tasa Conciliación Exacta", "=IF(B17>0,B11/B17,0)", PCT_FORMAT),
        ("C", "Tasa Operativa (+Tránsito)", "=IF(B17>0,(B11+B12)/B17,0)", PCT_FORMAT),
        ("D", "Partidas Abiertas", "=B17-B11", INT_FORMAT),
        ("E", "Total ERP (COP)", "=D17", COP_FORMAT),
        ("F", "Diferencia Neta (COP)", "=F17", COP_FORMAT),
        ("G", "Impacto Absoluto (COP)", "=G17", COP_FORMAT),
    ]

    ws.row_dimensions[4].height = 20
    ws.row_dimensions[5].height = 28
    for col_letter, title, formula, num_fmt in kpi_defs:
        lbl = ws[f"{col_letter}4"]
        lbl.value = title
        lbl.font = Font(name="Calibri", size=9.5, bold=True, color="FFFFFF")
        lbl.fill = PatternFill(start_color=SLATE, end_color=SLATE, fill_type="solid")
        lbl.alignment = Alignment(horizontal="center", vertical="center")
        lbl.border = CELL_BORDER

        val = ws[f"{col_letter}5"]
        val.value = formula
        val.font = Font(name="Calibri", size=13, bold=True, color=NAVY)
        val.fill = PatternFill(start_color=LIGHT_BG, end_color=LIGHT_BG, fill_type="solid")
        val.alignment = Alignment(horizontal="center", vertical="center")
        val.number_format = num_fmt
        val.border = CELL_BORDER

    # Encabezado tabla resumen (Fila 10)
    ws.merge_cells("A8:G8")
    ws["A8"] = "Resumen Dinámico por Estado de Conciliación"
    ws["A8"].font = Font(name="Calibri", size=12, bold=True, color=NAVY)

    table_headers = [
        "Estado de Conciliación",
        "Cantidad",
        "% Participación",
        "Monto ERP (COP)",
        "Monto Banco (COP)",
        "Diferencia Neta (COP)",
        "Diferencia Absoluta (COP)",
    ]
    ws.row_dimensions[10].height = 24
    for col_idx, text in enumerate(table_headers, start=1):
        cell = ws.cell(row=10, column=col_idx, value=text)
        cell.font = Font(name="Calibri", size=10.5, bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = CELL_BORDER

    # Filas 11 a 16: categorías con fórmulas dinámicas
    ref_estado = f"Detalle_Conciliacion!$M$2:$M${detail_last_row}"
    ref_erp = f"Detalle_Conciliacion!$G$2:$G${detail_last_row}"
    ref_bank = f"Detalle_Conciliacion!$H$2:$H${detail_last_row}"
    ref_diff = f"Detalle_Conciliacion!$I$2:$I${detail_last_row}"
    ref_abs = f"Detalle_Conciliacion!$J$2:$J${detail_last_row}"

    for offset, category in enumerate(CATEGORIES):
        r = 11 + offset
        ws.row_dimensions[r].height = 20

        c_cat = ws.cell(row=r, column=1, value=category)
        c_cnt = ws.cell(row=r, column=2, value=f"=COUNTIF({ref_estado},A{r})")
        c_pct = ws.cell(row=r, column=3, value=f"=IF($B$17>0,B{r}/$B$17,0)")
        c_erp = ws.cell(row=r, column=4, value=f"=SUMIF({ref_estado},A{r},{ref_erp})")
        c_bnk = ws.cell(row=r, column=5, value=f"=SUMIF({ref_estado},A{r},{ref_bank})")
        c_dif = ws.cell(row=r, column=6, value=f"=SUMIF({ref_estado},A{r},{ref_diff})")
        c_abs = ws.cell(row=r, column=7, value=f"=SUMIF({ref_estado},A{r},{ref_abs})")

        c_cnt.number_format = INT_FORMAT
        c_pct.number_format = PCT_FORMAT
        for mc in (c_erp, c_bnk, c_dif, c_abs):
            mc.number_format = COP_FORMAT

        for col_idx in range(1, 8):
            cell = ws.cell(row=r, column=col_idx)
            cell.border = CELL_BORDER
            if col_idx == 1:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    # Fila 17: Totales con SUM
    ws.row_dimensions[17].height = 23
    total_fill = PatternFill(start_color="E9EFF5", end_color="E9EFF5", fill_type="solid")
    total_font = Font(name="Calibri", size=10.5, bold=True, color=NAVY)

    ws.cell(row=17, column=1, value="TOTAL GENERAL")
    ws.cell(row=17, column=2, value="=SUM(B11:B16)").number_format = INT_FORMAT
    ws.cell(row=17, column=3, value="=SUM(C11:C16)").number_format = PCT_FORMAT
    ws.cell(row=17, column=4, value="=SUM(D11:D16)").number_format = COP_FORMAT
    ws.cell(row=17, column=5, value="=SUM(E11:E16)").number_format = COP_FORMAT
    ws.cell(row=17, column=6, value="=SUM(F11:F16)").number_format = COP_FORMAT
    ws.cell(row=17, column=7, value="=SUM(G11:G16)").number_format = COP_FORMAT

    for col_idx in range(1, 8):
        cell = ws.cell(row=17, column=col_idx)
        cell.fill = total_fill
        cell.font = total_font
        cell.border = CELL_BORDER

    # Gráfico nativo 1: Cantidad de partidas por estado
    chart1 = BarChart()
    chart1.type = "bar"
    chart1.style = 10
    chart1.title = "Partidas por Estado de Conciliación"
    chart1.x_axis.title = "Estado"
    chart1.y_axis.title = "Cantidad"
    data1 = Reference(ws, min_col=2, min_row=10, max_row=16)
    cats1 = Reference(ws, min_col=1, min_row=11, max_row=16)
    chart1.add_data(data1, titles_from_data=True)
    chart1.set_categories(cats1)
    chart1.legend = None
    chart1.width = 16
    chart1.height = 10
    ws.add_chart(chart1, "A20")

    # Gráfico nativo 2: Impacto económico absoluto de discrepancias abiertas (filas 12 a 16)
    chart2 = BarChart()
    chart2.type = "col"
    chart2.style = 11
    chart2.title = "Impacto Económico Absoluto de Discrepancias (COP)"
    chart2.y_axis.title = "COP"
    data2 = Reference(ws, min_col=7, min_row=12, max_row=16)
    cats2 = Reference(ws, min_col=1, min_row=12, max_row=16)
    chart2.add_data(data2, titles_from_data=False)
    chart2.set_categories(cats2)
    chart2.legend = None
    chart2.width = 16
    chart2.height = 10
    ws.add_chart(chart2, "E20")

    # Anchos de columna cómodos para tarjetas KPI
    col_widths = {"A": 32, "B": 22, "C": 22, "D": 22, "E": 22, "F": 24, "G": 26}
    for letter, width in col_widths.items():
        ws.column_dimensions[letter].width = width


def _build_open_items_sheet(wb: Workbook, detail_df: pd.DataFrame) -> None:
    """Construye la hoja `Partidas_Abiertas` priorizada por monto absoluto."""
    ws = wb.create_sheet(title="Partidas_Abiertas")
    open_df = (
        detail_df[detail_df["estado"] != CAT_CONCILIADA]
        .sort_values("abs_diferencia_cop", ascending=False)
        .reset_index(drop=True)
    )

    headers = [
        "Prioridad",
        "ID_Conciliacion",
        "Referencia",
        "Tipo",
        "Doc_ERP",
        "Mov_Banco",
        "Monto_ERP_COP",
        "Monto_Banco_COP",
        "Diferencia_COP",
        "Abs_Diferencia_COP",
        "Estado",
        "Dias_Diferencia",
        "Tercero_Descripcion",
        "Accion_Sugerida",
    ]
    ws.append(headers)

    header_fill = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = CELL_BORDER
    ws.row_dimensions[1].height = 24

    for row_idx, row in enumerate(open_df.itertuples(index=False), start=2):
        # Prioridad dinámica con fórmula IF basada en el impacto absoluto y el estado
        ws.cell(
            row=row_idx,
            column=1,
            value=f'=IF(OR(J{row_idx}>=1000000,K{row_idx}="{CAT_DUPLICADO}"),"Alta",IF(J{row_idx}>=100000,"Media","Baja"))',
        )
        ws.cell(row=row_idx, column=2, value=row.conciliacion_id)
        ws.cell(row=row_idx, column=3, value=row.referencia)
        ws.cell(row=row_idx, column=4, value=row.tipo)
        ws.cell(row=row_idx, column=5, value=row.doc_id)
        ws.cell(row=row_idx, column=6, value=row.mov_id)

        c_erp = ws.cell(row=row_idx, column=7, value=float(row.monto_erp))
        c_bank = ws.cell(row=row_idx, column=8, value=float(row.monto_banco))
        c_diff = ws.cell(row=row_idx, column=9, value=f"=G{row_idx}-H{row_idx}")
        c_abs = ws.cell(row=row_idx, column=10, value=f"=ABS(I{row_idx})")

        for money_cell in (c_erp, c_bank, c_diff, c_abs):
            money_cell.number_format = COP_FORMAT

        ws.cell(row=row_idx, column=11, value=row.estado)
        ws.cell(row=row_idx, column=12, value=int(row.dias_diferencia))
        ws.cell(row=row_idx, column=13, value=row.tercero_descripcion)
        ws.cell(row=row_idx, column=14, value=row.accion_sugerida)

    last_row = max(2, len(open_df) + 1)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:N{last_row}"
    _apply_status_conditional_formatting(ws, "K", last_row)

    # Formato condicional para Prioridad Alta
    high_rule = FormulaRule(
        formula=['$A2="Alta"'],
        fill=PatternFill(start_color=RED_FILL, end_color=RED_FILL, fill_type="solid"),
        font=Font(color=RED_TEXT, bold=True),
    )
    ws.conditional_formatting.add(f"A2:A{last_row}", high_rule)
    _auto_fit_columns(ws)


def _build_vba_guide_sheet(wb: Workbook) -> None:
    """Construye la hoja `Guia_Macro_VBA` con referencia de automatización en 1 clic."""
    ws = wb.create_sheet(title="Guia_Macro_VBA")
    ws.merge_cells("A1:B1")
    ws["A1"] = "GUÍA RÁPIDA: AUTOMATIZACIÓN EN 1 CLIC CON MACRO VBA (EXCEL DESKTOP)"
    ws["A1"].font = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    ws["A1"].fill = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    rows = [
        ("Objetivo", "Permitir que el analista de tesorería ejecute el pipeline Python y recalcule el reporte con un solo botón dentro de Excel."),
        ("Paso 1", "Guardar este libro como 'Libro de Excel habilitado para macros (*.xlsm)'."),
        ("Paso 2", "Abrir el editor VBA con Alt + F11 -> Insertar -> Módulo."),
        ("Paso 3", "Pegar la macro 'EjecutarConciliacionPython' de la sección inferior y ajustar la ruta del proyecto."),
        ("Paso 4", "En la pestaña 'Programador', insertar un botón en 'Resumen_Ejecutivo' y asignarlo a 'EjecutarConciliacionPython'."),
        ("Nota de Seguridad", "Este archivo se distribuye como .xlsx limpio (sin macros embebidas) para compatibilidad multiplataforma y seguridad corporativa."),
    ]

    for idx, (label, desc) in enumerate(rows, start=3):
        c1 = ws.cell(row=idx, column=1, value=label)
        c2 = ws.cell(row=idx, column=2, value=desc)
        c1.font = Font(name="Calibri", size=10.5, bold=True, color=NAVY)
        c1.fill = PatternFill(start_color=LIGHT_BG, end_color=LIGHT_BG, fill_type="solid")
        c1.border = CELL_BORDER
        c2.border = CELL_BORDER
        c2.alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[idx].height = 24

    ws["A10"] = "Código VBA de referencia:"
    ws["A10"].font = Font(name="Calibri", size=11, bold=True, color=NAVY)

    vba_lines = [
        "Sub EjecutarConciliacionPython()",
        '    Dim cmd As String',
        '    cmd = "cmd /c cd /d C:\\ruta\\conciliacion-bancaria-excel && .venv\\Scripts\\python.exe main.py"',
        "    Shell cmd, vbNormalFocus",
        "    Application.CalculateFullRebuild",
        '    MsgBox "Conciliación ejecutada. Reabra el reporte actualizado.", vbInformation, "Conciliación Bancaria"',
        "End Sub",
    ]
    code_fill = PatternFill(start_color="F6F8FA", end_color="F6F8FA", fill_type="solid")
    code_font = Font(name="Consolas", size=10, color="1F2328")
    for offset, line in enumerate(vba_lines):
        r = 11 + offset
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        cell = ws.cell(row=r, column=1, value=line)
        cell.font = code_font
        cell.fill = code_fill
        ws.row_dimensions[r].height = 19

    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 96


def generate_excel_report(
    detail_df: pd.DataFrame,
    output_path: Path = EXCEL_REPORT_PATH,
) -> Path:
    """Crea el libro Excel completo con fórmulas vivas, formato condicional y gráficos."""
    ensure_directories()
    output_path.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    # Primero creamos Detalle_Conciliacion para conocer la última fila exacta
    detail_last_row = _build_detail_sheet(wb, detail_df)
    _build_executive_summary_sheet(wb, detail_last_row)
    _build_open_items_sheet(wb, detail_df)
    _build_vba_guide_sheet(wb)

    # Asegurar orden ejecutivo de pestañas
    desired_order = [
        "Resumen_Ejecutivo",
        "Detalle_Conciliacion",
        "Partidas_Abiertas",
        "Guia_Macro_VBA",
    ]
    wb._sheets = [wb[name] for name in desired_order]

    wb.save(output_path)
    return output_path
