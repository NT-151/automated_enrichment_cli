"""Shared openpyxl formatting helpers."""
from __future__ import annotations

from openpyxl.styles import Border, Font, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

BOLD = Font(bold=True)
GROUP_EDGE = Side(style="medium", color="000000")
HEADER_EDGE = Side(style="medium", color="000000")

WIDE = {"Address": 70, "Office Locations": 60, "Service Lines": 60, "Legal Name": 40}


def write_table(ws: Worksheet, columns: list[str], rows: list[list], group_ends: set[int] | None = None):
    """Header + rows. group_ends = 0-based row indexes after which a thick line is drawn."""
    ws.append(columns)
    for c in ws[1]:
        c.font = BOLD
        c.border = Border(bottom=HEADER_EDGE)
    for r in rows:
        ws.append(r)
    for i in group_ends or ():
        for c in ws[i + 2]:
            c.border = Border(bottom=GROUP_EDGE)
    ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = ws.dimensions
    for idx, name in enumerate(columns, 1):
        ws.column_dimensions[get_column_letter(idx)].width = WIDE.get(name, 8 if name == "Model" else 24)
