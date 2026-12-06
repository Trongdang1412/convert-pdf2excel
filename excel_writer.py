from __future__ import annotations

from io import BytesIO

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from invoice_parser import FIELD_MAP, expand_rows


def build_workbook(rows: list[dict], field_keys: list[str]) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Hoa don"

    fields = [FIELD_MAP[k] for k in field_keys if k in FIELD_MAP]
    headers = ["STT"] + [f.label for f in fields] + ["Ghi chú"]
    ws.append(headers)

    head_fill = PatternFill("solid", fgColor="1F4E78")
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border

    # Hóa đơn nhiều thuế suất -> nhiều dòng, cùng STT
    for i, inv in enumerate(rows, start=1):
        for row in expand_rows(inv):
            ws.append([i] + [row.get(f.key) for f in fields] + ["; ".join(row.get("errors") or [])])

    last = ws.max_row
    for col_idx, f in enumerate(fields, start=2):
        for r in range(2, last + 1):
            cell = ws.cell(r, col_idx)
            if f.kind == "number":
                cell.number_format = "#,##0"
            elif f.kind == "rate":
                cell.number_format = "General"  # "0.##" sẽ hiện "8." trong Excel
                cell.alignment = Alignment(horizontal="center")
            elif f.kind == "date":
                cell.number_format = "DD/MM/YYYY"
                cell.alignment = Alignment(horizontal="center")

    # Dòng tổng cộng cho các cột tiền
    if rows and any(f.kind == "number" for f in fields):
        total_row = last + 1
        ws.cell(total_row, 1, "Tổng").font = Font(bold=True)
        for col_idx, f in enumerate(fields, start=2):
            if f.kind == "number":
                L = get_column_letter(col_idx)
                c = ws.cell(total_row, col_idx, f"=SUM({L}2:{L}{last})")
                c.number_format = "#,##0"
                c.font = Font(bold=True)

    for r in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for c in r:
            c.border = border

    widths = {"Tên file": 34, "Đơn vị bán hàng": 42, "Đơn vị mua hàng": 42, "Ghi chú": 40}
    for col_idx, h in enumerate(headers, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = widths.get(h, max(12, len(h) + 4))
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{last}"

    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()
