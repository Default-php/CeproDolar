from __future__ import annotations

import argparse
import json
import os
#from DolarAPICall import dolares, euros
from copy import copy
from dataclasses import dataclass
from datetime import datetime
from typing import Any, Iterable

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter


MONTHS_ES = {
    1: "ENERO",
    2: "FEBRERO",
    3: "MARZO",
    4: "ABRIL",
    5: "MAYO",
    6: "JUNIO",
    7: "JULIO",
    8: "AGOSTO",
    9: "SEPTIEMBRE",
    10: "OCTUBRE",
    11: "NOVIEMBRE",
    12: "DICIEMBRE",
}


TITLE_FILL = PatternFill("solid", fgColor="2F2F2F")
HEADER_FILL = PatternFill("solid", fgColor="2F2F2F")
TITLE_FONT = Font(bold=True, color="FFFFFF")
HEADER_FONT = Font(bold=True, color="FFFFFF")
CENTER = Alignment(horizontal="center", vertical="center")
DATE_FORMAT = "d/m/yy"
NUMBER_FORMAT = "0.00"

# Widespread, simple widths similar to the template
WIDTHS = {
    1: 12, 2: 12, 3: 12,
    4: 12, 5: 12, 6: 12,
    7: 12, 8: 12, 9: 12,
    10: 12, 11: 12, 12: 12,
    13: 12, 14: 12, 15: 12,
    16: 12, 17: 12, 18: 12,
    19: 12, 20: 12, 21: 12,
}


def read_json_any(path_or_text: str) -> list[dict[str, Any]]:
    """Read JSON from a file path or directly from a JSON string."""
    if os.path.exists(path_or_text):
        with open(path_or_text, "r", encoding="utf-8") as f:
            return json.load(f)
    return json.loads(path_or_text)


def normalize_records(records: list[dict[str, Any]], currency: str) -> pd.DataFrame:
    df = pd.DataFrame(records).copy()
    if df.empty:
        return pd.DataFrame(columns=["fecha", "valor", "periodo", "currency"])

    if "fecha" not in df.columns:
        raise ValueError(f"El JSON de {currency} no contiene la clave obligatoria 'fecha'.")
    if "promedio" not in df.columns:
        raise ValueError(f"El JSON de {currency} no contiene la clave obligatoria 'promedio'.")

    df["fecha"] = pd.to_datetime(df["fecha"], errors="coerce")
    df = df.dropna(subset=["fecha"])
    df["valor"] = pd.to_numeric(df["promedio"], errors="coerce")
    df = df.dropna(subset=["valor"])

    # Evita duplicados por fecha, conservando el último registro
    df = df.sort_values("fecha").drop_duplicates(subset=["fecha"], keep="last")
    df["periodo"] = df["fecha"].dt.to_period("M")
    df["currency"] = currency
    return df[["fecha", "valor", "periodo", "currency"]]


def last_n_periods(*period_lists: Iterable[pd.Period], n: int = 6) -> list[pd.Period]:
    unique_periods = sorted(set().union(*[set(pl) for pl in period_lists]))
    return unique_periods[-n:]


def copy_cell_style(src, dst) -> None:
    """Copy only the visual style from one cell to another."""
    if src.has_style:
        dst.font = copy(src.font)
        dst.fill = copy(src.fill)
        dst.border = copy(src.border)
        dst.alignment = copy(src.alignment)
        dst.number_format = src.number_format
        dst.protection = copy(src.protection)


def clear_sheet(ws) -> None:
    """Remove values, merges and reset a reasonable area of the sheet."""
    if ws.merged_cells.ranges:
        for merged in list(ws.merged_cells.ranges):
            ws.unmerge_cells(str(merged))

    # Clear a generous working area
    for row in ws.iter_rows(min_row=1, max_row=max(ws.max_row, 200), min_col=1, max_col=max(ws.max_column, 40)):
        for cell in row:
            cell.value = None


def style_month_block(ws, start_col: int, month_label: str) -> None:
    # Title row (merged across 3 cols)
    title_cell = ws.cell(row=3, column=start_col)
    ws.merge_cells(start_row=3, start_column=start_col, end_row=3, end_column=start_col + 2)
    title_cell.value = month_label
    title_cell.fill = TITLE_FILL
    title_cell.font = TITLE_FONT
    title_cell.alignment = CENTER

    # Header row
    headers = ["FECHA", "BS. / USD", "BS. / EUR"]
    for i, header in enumerate(headers):
        c = ws.cell(row=4, column=start_col + i)
        c.value = header
        c.fill = HEADER_FILL
        c.font = HEADER_FONT
        c.alignment = CENTER

    # Column widths
    for offset in range(3):
        ws.column_dimensions[get_column_letter(start_col + offset)].width = 12

    ws.row_dimensions[3].height = 20
    ws.row_dimensions[4].height = 18


def build_month_block(ws, start_col: int, month_df: pd.DataFrame, template_row: int = 5) -> int:
    """
    Write one month block starting on row 5.
    Returns the last written row.
    """
    row = 5
    for _, rec in month_df.iterrows():
        date_cell = ws.cell(row=row, column=start_col)
        usd_cell = ws.cell(row=row, column=start_col + 1)
        eur_cell = ws.cell(row=row, column=start_col + 2)

        date_cell.value = rec["fecha"].to_pydatetime()
        date_cell.number_format = DATE_FORMAT
        date_cell.alignment = CENTER

        usd_cell.value = None if pd.isna(rec.get("usd")) else float(rec.get("usd"))
        eur_cell.value = None if pd.isna(rec.get("eur")) else float(rec.get("eur"))

        usd_cell.number_format = NUMBER_FORMAT
        eur_cell.number_format = NUMBER_FORMAT
        usd_cell.alignment = CENTER
        eur_cell.alignment = CENTER
        date_cell.alignment = CENTER

        row += 1

    return row - 1


def fill_template_styles_for_rows(ws, start_col: int, end_col: int, start_row: int, end_row: int, template_row: int = 5) -> None:
    """
    Make additional rows visually consistent with the template by copying style
    from the first data row downwards.
    """
    if end_row <= template_row:
        return

    for row in range(template_row, end_row + 1):
        for col in range(start_col, end_col + 1):
            src = ws.cell(row=template_row, column=col)
            dst = ws.cell(row=row, column=col)
            if row != template_row:
                copy_cell_style(src, dst)
            # Keep data alignment and number formats for cells written later
            if col == start_col:
                dst.alignment = CENTER
                if row >= 5:
                    dst.number_format = DATE_FORMAT
            else:
                dst.alignment = CENTER
                if row >= 5:
                    dst.number_format = NUMBER_FORMAT


def make_output(
    dolares,
    euros,
    output_xlsx: str,
    template_xlsx: str | None = None,
    months: int = 6,
) -> None:
    try:
        usd_records = dolares
        eur_records = euros

        usd_df = normalize_records(usd_records, "USD")
        eur_df = normalize_records(eur_records, "EUR")

        if usd_df.empty and eur_df.empty:
            raise ValueError("Both JSON objects are empty.")

        periods = last_n_periods(usd_df["periodo"], eur_df["periodo"], n=months)
        if not periods:
            raise ValueError("Valid periods weren't found in the JSON.")

        # Create workbook
        if template_xlsx and os.path.exists(template_xlsx):
            wb = load_workbook(template_xlsx)
            ws = wb[wb.sheetnames[0]]
        else:
            wb = Workbook()
            ws = wb.active
            ws.title = "BCV"

        clear_sheet(ws)

        # General style
        ws.sheet_view.showGridLines = True
        ws.freeze_panes = "A5"

        # Determine how many blocks are needed and size the sheet
        total_cols = len(periods) * 3
        for col in range(1, total_cols + 1):
            ws.column_dimensions[get_column_letter(col)].width = 12

        # Build blocks
        for idx, period in enumerate(periods):
            start_col = idx * 3 + 1
            month_label = MONTHS_ES[period.month]
            style_month_block(ws, start_col, month_label)

            usd_m = usd_df.loc[usd_df["periodo"] == period, ["fecha", "valor"]].rename(columns={"valor": "usd"})
            eur_m = eur_df.loc[eur_df["periodo"] == period, ["fecha", "valor"]].rename(columns={"valor": "eur"})

            merged = pd.merge(
                usd_m,
                eur_m,
                on="fecha",
                how="outer",
            ).sort_values("fecha")

            # If one currency has no records in the month, still keep the month block
            if merged.empty:
                merged = pd.DataFrame(columns=["fecha", "usd", "eur"])

            # Ensure numeric cells are clean
            for c in ["usd", "eur"]:
                if c not in merged.columns:
                    merged[c] = None

            last_row = build_month_block(ws, start_col, merged)

            # Extend style to all written rows in this block
            fill_template_styles_for_rows(ws, start_col, start_col + 2, 5, max(last_row, 5))

        # Optional title area (kept blank to preserve the template look)
        # You can uncomment these lines if you want a top banner:
        # ws["A1"] = "TASA BCV"
        # ws["A1"].font = Font(bold=True, size=14)

        wb.save(output_xlsx)
        print(f'Archivo generado: {output_xlsx}')
    except Exception as e:
        print(f"Archivo no generado, detalle: {e}")



#def parse_args() -> argparse.Namespace:
#    p = argparse.ArgumentParser(description="Genera un XLSX de tasas BCV USD/EUR por mes.")#
#    p.add_argument("usd_json", help="Ruta al JSON histórico de dólar (o el JSON en texto).")
#    p.add_argument("eur_json", help="Ruta al JSON histórico de euros (o el JSON en texto).")#
#    p.add_argument("output_xlsx", help="Ruta de salida del archivo XLSX.")
#    p.add_argument(
#        "--template",
#        default=None,
#        help="Plantilla XLSX opcional para conservar el estilo visual.",
#    )
#    p.add_argument(
#        "--months",
#        type=int,
#        default=6,
#        help="Cantidad de meses a incluir (por defecto 6).",
#    )
#    return p.parse_args()


def main() -> None:
    #args = parse_args()
    make_output(
        dolares=100,
        euros=200,
        output_xlsx="Tasas del día.xlsx",
        template_xlsx="Template",
        months=6,
    )


if __name__ == "__main__":
    main()
