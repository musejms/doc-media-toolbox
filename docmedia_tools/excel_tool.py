"""table_to_excel: JSON table data -> formatted XLSX."""
from __future__ import annotations

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .common import ensure_output_path, file_result

HEADER_FILL = PatternFill("solid", fgColor="0B3542")
HEADER_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(name="Calibri", bold=True, color="0B3542", size=15)
BAND_FILL = PatternFill("solid", fgColor="E8F1F3")
THIN = Side(style="thin", color="C9D6DB")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def _normalize(data):
    """Accept {headers, rows} | [{col: val}, ...] | [[...], ...] (first row = headers)."""
    if isinstance(data, dict):
        headers = data.get("headers")
        rows = data.get("rows")
        if not headers or rows is None:
            raise ValueError("data object must contain 'headers' and 'rows'")
        return [str(h) for h in headers], [list(r) for r in rows]
    if isinstance(data, list) and data:
        if all(isinstance(r, dict) for r in data):
            headers = []
            for r in data:
                for k in r:
                    if k not in headers:
                        headers.append(k)
            return headers, [[r.get(h) for h in headers] for r in data]
        if all(isinstance(r, (list, tuple)) for r in data):
            return [str(h) for h in data[0]], [list(r) for r in data[1:]]
    raise ValueError("data must be {headers, rows}, a list of objects, or a list of rows")


def table_to_excel(data, output_path: str, sheet_name: str = "Sheet1",
                   title: str | None = None) -> dict:
    headers, rows = _normalize(data)
    if not headers:
        raise ValueError("at least one column is required")
    path = ensure_output_path(output_path, {".xlsx"})

    wb = Workbook()
    ws = wb.active
    ws.title = (sheet_name or "Sheet1")[:31]
    ncols = len(headers)
    header_row = 1
    if title:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
        c = ws.cell(row=1, column=1, value=str(title))
        c.font = TITLE_FONT
        ws.row_dimensions[1].height = 26
        header_row = 2

    for c, h in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=c, value=h)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
    ws.row_dimensions[header_row].height = 30

    for r, row in enumerate(rows):
        excel_row = header_row + 1 + r
        for c in range(ncols):
            value = row[c] if c < len(row) else None
            cell = ws.cell(row=excel_row, column=c + 1, value=value)
            cell.font = Font(name="Calibri", size=11)
            cell.border = BORDER
            cell.alignment = Alignment(vertical="center", wrap_text=True,
                                       horizontal="right" if isinstance(value, (int, float)) and not isinstance(value, bool) else "left")
            if r % 2 == 1:
                cell.fill = BAND_FILL
            if isinstance(value, float):
                cell.number_format = '#,##0.00'
            elif isinstance(value, int) and not isinstance(value, bool):
                cell.number_format = '#,##0'

    # Column widths from content, capped for readability.
    for c, h in enumerate(headers, start=1):
        longest = len(str(h))
        for row in rows:
            if c - 1 < len(row) and row[c - 1] is not None:
                longest = max(longest, len(str(row[c - 1])))
        ws.column_dimensions[get_column_letter(c)].width = min(max(longest + 3, 12), 42)

    ws.freeze_panes = ws.cell(row=header_row + 1, column=1).coordinate
    if rows:
        ws.auto_filter.ref = (
            f"A{header_row}:{get_column_letter(ncols)}{header_row + len(rows)}"
        )
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape" if ncols > 6 else "portrait"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = f"{header_row}:{header_row}"

    wb.save(str(path))
    result = file_result(path)
    result.update({"sheet_name": ws.title, "columns": ncols,
                   "rows": len(rows), "headers": headers})
    return result
