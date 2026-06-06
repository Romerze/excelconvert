from __future__ import annotations

import argparse
from pathlib import Path
import re

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


REPORT_SHEET = "Cuadro_Word"
CONTROL_SHEET = "Datos_Contenedores"


def clean(value) -> str:
    return re.sub(r"\s+", " ", str(value or "").strip()).upper()


def numeric(value) -> float:
    if value in (None, ""):
        return 0.0
    try:
        return float(str(value).replace(",", ""))
    except ValueError:
        return 0.0


def fmt_size(value) -> str:
    text = clean(value)
    if "MENOR" in text and "2.5" in text:
        return "< 2.5"
    if "2.5" in text and ("UP" in text or "MAYOR" in text):
        return "2.5 UP"
    return str(value or "").strip()


def fmt_net(value: float) -> float:
    return round(value, 3)


def thin_border() -> Border:
    line = Side(style="thin", color="000000")
    return Border(left=line, right=line, top=line, bottom=line)


def set_cell(cell, value, *, bold=False, fill=None, size=8, italic=False):
    cell.value = value
    cell.font = Font(name="Arial", size=size, bold=bold, italic=italic, color="000000")
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = thin_border()
    if fill:
        cell.fill = PatternFill("solid", fgColor=fill)


def safe_merge(ws, start_row, start_col, end_row, end_col):
    if end_row > start_row or end_col > start_col:
        ws.merge_cells(
            start_row=start_row,
            start_column=start_col,
            end_row=end_row,
            end_column=end_col,
        )


def find_header_sheet(wb):
    for ws in wb.worksheets:
        for row in range(1, min(ws.max_row, 25) + 1):
            row_values = [clean(ws.cell(row, col).value) for col in range(1, min(ws.max_column, 40) + 1)]
            if "LOTE" in row_values and "CALIBRE" in row_values:
                return ws, row
    raise ValueError("No encontre una hoja con encabezados LOTE/CALIBRE.")


def find_col(headers: dict[int, str], *keywords: str) -> int:
    keys = [keyword.upper() for keyword in keywords]
    for col, text in headers.items():
        if all(key in text for key in keys):
            return col
    raise ValueError(f"No encontre columna con: {' + '.join(keywords)}")


def detect_layout(src, header_row: int):
    headers = {col: clean(src.cell(header_row, col).value) for col in range(1, src.max_column + 1)}
    upper_row = {col: clean(src.cell(header_row - 1, col).value) for col in range(1, src.max_column + 1)}

    layout = {
        "lot": find_col(headers, "LOTE"),
        "size": find_col(headers, "CALIBRE"),
        "prod": find_col(headers, "FECHA", "PRODUCCION"),
        "exp": find_col(headers, "FECHA", "VENCIMIENTO"),
        "qty_tm": find_col(headers, "CANTIDAD", "ASIGNADA"),
        "assigned_boxes": find_col(headers, "CAJAS", "ASIGNADAS"),
    }

    total_col = None
    for col in range(layout["assigned_boxes"] + 1, src.max_column + 1):
        if "TOTAL" in headers.get(col, "") or "TOTAL DE CAJAS" in upper_row.get(col, ""):
            total_col = col
            break

    if total_col is None:
        total_col = src.max_column + 1

    container_cols = []
    for col in range(layout["assigned_boxes"] + 1, total_col):
        container = src.cell(header_row, col).value
        if container not in (None, ""):
            container_cols.append((col, str(container).strip()))

    if not container_cols:
        raise ValueError("No encontre columnas de contenedores despues de CAJAS ASIGNADAS.")

    return layout, container_cols


def build_rows(src, header_row: int, layout: dict[str, int], container_cols):
    total_row = None
    for row in range(header_row + 1, src.max_row + 1):
        if clean(src.cell(row, layout["lot"]).value) == "TOTAL":
            total_row = row
            break
    data_end = total_row - 1 if total_row else src.max_row

    last_meta = {}
    grouped = {container: [] for _, container in container_cols}

    for row in range(header_row + 1, data_end + 1):
        lote = src.cell(row, layout["lot"]).value
        if lote not in (None, ""):
            last_meta = {
                "lot": lote,
                "size": src.cell(row, layout["size"]).value,
                "prod": src.cell(row, layout["prod"]).value,
                "exp": src.cell(row, layout["exp"]).value,
            }
        if not last_meta:
            continue

        assigned_boxes = numeric(src.cell(row, layout["assigned_boxes"]).value)
        qty_tm = numeric(src.cell(row, layout["qty_tm"]).value)
        factor = qty_tm / assigned_boxes if assigned_boxes else 0

        for col, container in container_cols:
            cartons = numeric(src.cell(row, col).value)
            if cartons <= 0:
                continue
            grouped[container].append(
                {
                    "lot": last_meta["lot"],
                    "size": fmt_size(last_meta["size"]),
                    "prod": last_meta["prod"],
                    "exp": last_meta["exp"],
                    "cartons": int(cartons) if cartons.is_integer() else cartons,
                    "net": fmt_net(cartons * factor),
                }
            )

    return grouped


def write_output(grouped, output_path: Path):
    wb = Workbook()
    report = wb.active
    report.title = REPORT_SHEET
    control = wb.create_sheet(CONTROL_SHEET)

    report.sheet_view.showGridLines = False
    control.sheet_view.showGridLines = False
    report.freeze_panes = "A2"
    control.freeze_panes = "A2"

    headers = [
        "CONTAINERS",
        "LOT",
        "SIZE",
        "PRODUCTION\nDATE",
        "EXPIRY\nDATE",
        "CARTONS",
        "NET\nWEIGHT\nMT",
        "GROSS\nWEIGHT\nMT",
    ]
    for col_idx, header in enumerate(headers, 1):
        set_cell(report.cell(1, col_idx), header, bold=True, fill="D9D9D9", size=8, italic=True)

    for col_idx, width in enumerate([18, 13, 8, 13, 13, 9, 11, 11], 1):
        report.column_dimensions[get_column_letter(col_idx)].width = width
    report.row_dimensions[1].height = 34

    row_cursor = 2
    block_ranges = {}
    for container, rows in grouped.items():
        if not rows:
            continue
        start = row_cursor
        for item in rows:
            values = [
                container,
                item["lot"],
                item["size"],
                item["prod"],
                item["exp"],
                item["cartons"],
                item["net"],
                None,
            ]
            for col_idx, value in enumerate(values, 1):
                set_cell(report.cell(row_cursor, col_idx), value, size=7)
            report.cell(row_cursor, 7).number_format = "0.000"
            report.cell(row_cursor, 8).number_format = "0.000"
            report.row_dimensions[row_cursor].height = 13
            row_cursor += 1

        end = row_cursor - 1
        block_ranges[container] = (start, end)
        safe_merge(report, start, 1, end, 1)
        safe_merge(report, start, 8, end, 8)
        report.cell(start, 8).value = (
            f'=IFERROR(INDEX({CONTROL_SHEET}!$E$2:$E$200,'
            f'MATCH(A{start},{CONTROL_SHEET}!$A$2:$A$200,0)),"")'
        )
        report.cell(start, 1).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        report.cell(start, 8).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    control_headers = [
        "CONTAINER",
        "NET TOTAL MT",
        "TARA MT",
        "GROSS MANUAL MT",
        "GROSS FINAL MT",
        "SEAL SGS",
        "SEAL CUSTOMS",
    ]
    for col_idx, header in enumerate(control_headers, 1):
        set_cell(control.cell(1, col_idx), header, bold=True, fill="D9D9D9", size=9)

    for row_idx, (container, (start, end)) in enumerate(block_ranges.items(), 2):
        set_cell(control.cell(row_idx, 1), container, size=9)
        set_cell(control.cell(row_idx, 2), f"=SUM({REPORT_SHEET}!G{start}:G{end})", size=9)
        set_cell(control.cell(row_idx, 3), None, size=9)
        set_cell(control.cell(row_idx, 4), None, size=9)
        set_cell(
            control.cell(row_idx, 5),
            f'=IF(D{row_idx}<>"",D{row_idx},IF(C{row_idx}<>"",B{row_idx}+C{row_idx},""))',
            size=9,
        )
        set_cell(control.cell(row_idx, 6), None, size=9)
        set_cell(control.cell(row_idx, 7), None, size=9)
        for col_idx in range(2, 6):
            control.cell(row_idx, col_idx).number_format = "0.000"

    for col_idx, width in enumerate([20, 14, 12, 17, 15, 14, 16], 1):
        control.column_dimensions[get_column_letter(col_idx)].width = width

    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.save(output_path)


def main():
    parser = argparse.ArgumentParser(description="Genera el cuadro Word desde un Excel de embarque.")
    parser.add_argument("excel", help="Ruta del Excel recibido")
    parser.add_argument("-o", "--output", help="Ruta del Excel de salida")
    args = parser.parse_args()

    input_path = Path(args.excel)
    if not input_path.exists():
        raise FileNotFoundError(input_path)

    output_path = Path(args.output) if args.output else input_path.with_name(f"{input_path.stem}_solo_cuadro.xlsx")
    source_wb = load_workbook(input_path, data_only=False)
    src, header_row = find_header_sheet(source_wb)
    layout, container_cols = detect_layout(src, header_row)
    grouped = build_rows(src, header_row, layout, container_cols)
    write_output(grouped, output_path)
    print(output_path.resolve())


if __name__ == "__main__":
    main()
