"""
India Automotives Warehouse Incentive Tracker — Styled Excel Export (openpyxl).

Generates executive HDFC-themed .xlsx workbooks:
  - Navy (#002B5C) title banner
  - Blue (#1E40AF) subtitle with date period
  - Red (#ED1C24) bottom border on column headers
  - Frozen header rows, auto-filter, alternating row shading (#FAFCFF)
  - Green/Red/Amber status cell highlights
  - Indian currency format (₹#,##0) & SUBTOTAL(109,...) total rows
"""

from __future__ import annotations

import io
from datetime import datetime
from typing import Any, Dict, List, Optional, Sequence, Tuple

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Brand Colors & Styles
# ---------------------------------------------------------------------------

NAVY = "002B5C"
BLUE = "1E40AF"
RED = "ED1C24"
DARK_HEADER = "0F294A"
ALT_ROW = "FAFCFF"
TOTAL_BG = "E8EFFA"
BORDER_COLOR = "CBD5E1"

GREEN_BG = "DCFCE7"
GREEN_FG = "166534"
RED_BG = "FEE2E2"
RED_FG = "991B1B"
AMBER_BG = "FEF3C7"
AMBER_FG = "92400E"
NEUTRAL_BG = "F1F5F9"
NEUTRAL_FG = "334155"

_THIN_SIDE = Side(style="thin", color=BORDER_COLOR)
_RED_THICK = Side(style="medium", color=RED)
_NAVY_THIN = Side(style="thin", color=NAVY)
_NAVY_DOUBLE = Side(style="double", color=NAVY)

CELL_BORDER = Border(left=_THIN_SIDE, right=_THIN_SIDE, top=_THIN_SIDE, bottom=_THIN_SIDE)
HEADER_BORDER = Border(left=_THIN_SIDE, right=_THIN_SIDE, top=_THIN_SIDE, bottom=_RED_THICK)
TOTAL_BORDER = Border(left=_THIN_SIDE, right=_THIN_SIDE, top=_NAVY_THIN, bottom=_NAVY_DOUBLE)

TITLE_FILL = PatternFill("solid", fgColor=NAVY)
SUBTITLE_FILL = PatternFill("solid", fgColor=BLUE)
HEADER_FILL = PatternFill("solid", fgColor=DARK_HEADER)
ALT_FILL = PatternFill("solid", fgColor=ALT_ROW)
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")
TOTAL_FILL = PatternFill("solid", fgColor=TOTAL_BG)

TITLE_FONT = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
SUBTITLE_FONT = Font(name="Calibri", size=10, italic=True, color="E2E8F0")
HEADER_FONT = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
DATA_FONT = Font(name="Calibri", size=10, color="0F172A")
TOTAL_FONT = Font(name="Calibri", size=10, bold=True, color=NAVY)
SECTION_FONT = Font(name="Calibri", size=11, bold=True, color=NAVY)

INR_FMT = "₹#,##0"
RATE_FMT = "₹#,##0.00"
INT_FMT = "#,##0"
PCT_FMT = "0.0%"

# Column spec tuple: (header_label, dict_key, kind, width)
# kind in: "text", "center", "int", "inr", "rate", "pct", "status"
ColSpec = Tuple[str, str, str, int]


def _apply_status_style(cell: Any, val: Any) -> None:
    s = str(val or "").strip().lower()
    if s == "eligible" or s == "yes":
        cell.fill = PatternFill("solid", fgColor=GREEN_BG)
        cell.font = Font(name="Calibri", size=10, bold=True, color=GREEN_FG)
    elif "no floor" in s:
        cell.fill = PatternFill("solid", fgColor=NEUTRAL_BG)
        cell.font = Font(name="Calibri", size=10, bold=True, color=NEUTRAL_FG)
    elif "below" in s or "gate" in s or "<" in s or "not eligible" in s or "low" in s:
        cell.fill = PatternFill("solid", fgColor=RED_BG)
        cell.font = Font(name="Calibri", size=10, bold=True, color=RED_FG)
    elif s:
        cell.fill = PatternFill("solid", fgColor=AMBER_BG)
        cell.font = Font(name="Calibri", size=10, bold=True, color=AMBER_FG)
    cell.alignment = Alignment(horizontal="center", vertical="center")


def _write_banner(ws: Any, title: str, subtitle: str, num_cols: int) -> None:
    end_col = get_column_letter(max(1, num_cols))

    ws.merge_cells(f"A1:{end_col}1")
    c1 = ws["A1"]
    c1.value = title
    c1.font = TITLE_FONT
    c1.fill = TITLE_FILL
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 30

    ws.merge_cells(f"A2:{end_col}2")
    c2 = ws["A2"]
    c2.value = subtitle
    c2.font = SUBTITLE_FONT
    c2.fill = SUBTITLE_FILL
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20

    ws.row_dimensions[3].height = 8


def _populate_table_sheet(
    ws: Any,
    title: str,
    period_label: str,
    col_specs: Sequence[ColSpec],
    rows: Sequence[Dict[str, Any]],
    subtotal_kinds: Sequence[str] = ("int", "inr"),
    skip_subtotal_keys: Sequence[str] = ("rate", "min_qty", "num_binners", "binners_count"),
) -> None:
    ws.views.sheetView[0].showGridLines = True
    num_cols = max(1, len(col_specs))
    gen_ts = datetime.now().strftime("%d-%b-%Y %H:%M")
    subtitle = f"India Automotives  |  Period: {period_label}  |  Generated: {gen_ts}"

    _write_banner(ws, title, subtitle, num_cols)

    header_row = 4
    ws.row_dimensions[header_row].height = 26
    for c_idx, (label, _key, kind, width) in enumerate(col_specs, start=1):
        cell = ws.cell(row=header_row, column=c_idx, value=label)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.border = HEADER_BORDER
        h_align = "right" if kind in ("int", "inr", "rate", "pct") else ("center" if kind in ("center", "status") else "left")
        cell.alignment = Alignment(horizontal=h_align, vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(c_idx)].width = width

    data_start = 5
    for r_offset, rec in enumerate(rows):
        r_idx = data_start + r_offset
        ws.row_dimensions[r_idx].height = 20
        row_fill = ALT_FILL if r_offset % 2 == 1 else WHITE_FILL
        for c_idx, (_label, key, kind, _width) in enumerate(col_specs, start=1):
            val = rec.get(key, "")
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.border = CELL_BORDER
            cell.fill = row_fill
            cell.font = DATA_FONT

            if kind == "inr":
                cell.number_format = INR_FMT
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif kind == "rate":
                cell.number_format = RATE_FMT
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif kind == "int":
                cell.number_format = INT_FMT
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif kind == "pct":
                cell.number_format = PCT_FMT
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif kind == "status":
                _apply_status_style(cell, val)
            elif kind == "center":
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    data_end = data_start + len(rows) - 1

    if rows:
        total_row = data_end + 1
        ws.row_dimensions[total_row].height = 23
        for c_idx, (_label, key, kind, _width) in enumerate(col_specs, start=1):
            cell = ws.cell(row=total_row, column=c_idx)
            cell.fill = TOTAL_FILL
            cell.border = TOTAL_BORDER
            cell.font = TOTAL_FONT

            if c_idx == 1:
                cell.value = f"TOTAL ({len(rows)} rows)"
                cell.alignment = Alignment(horizontal="left", vertical="center")
            elif kind in subtotal_kinds and key not in skip_subtotal_keys:
                col_let = get_column_letter(c_idx)
                cell.value = f"=SUBTOTAL(109,{col_let}{data_start}:{col_let}{data_end})"
                cell.number_format = INR_FMT if kind == "inr" else INT_FMT
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.value = ""

        # Auto-filter spans header + data (excluding TOTAL row)
        ws.auto_filter.ref = f"A{header_row}:{get_column_letter(num_cols)}{data_end}"
    else:
        ws.merge_cells(f"A{data_start}:{get_column_letter(num_cols)}{data_start}")
        empty_cell = ws.cell(row=data_start, column=1, value="No records match the active filters.")
        empty_cell.font = Font(name="Calibri", size=10, italic=True, color="64748B")
        empty_cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[data_start].height = 24
        ws.auto_filter.ref = f"A{header_row}:{get_column_letter(num_cols)}{header_row}"

    ws.freeze_panes = f"A{data_start}"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


def _build_overview_sheet(
    ws: Any,
    period_label: str,
    kpis: Dict[str, Any],
    daily_totals: Sequence[Dict[str, Any]],
    cfg: Dict[str, Any],
) -> None:
    ws.views.sheetView[0].showGridLines = True
    gen_ts = datetime.now().strftime("%d-%b-%Y %H:%M")
    subtitle = f"India Automotives  |  Period: {period_label}  |  Generated: {gen_ts}"
    _write_banner(ws, "WAREHOUSE INCENTIVE TRACKER — EXECUTIVE OVERVIEW", subtitle, 10)

    # KPI Summary Cards Block (Rows 4-6)
    cards = [
        ("TOTAL POOL (₹)", kpis.get("total_pool", 0), NAVY, INR_FMT),
        ("PICKER POOL (₹)", kpis.get("picker_pool", 0), BLUE, INR_FMT),
        ("CHECKER POOL (₹)", kpis.get("checker_pool", 0), "0F766E", INR_FMT),
        ("HELPER POOL (₹)", kpis.get("helper_pool", 0), "7C3AED", INR_FMT),
        ("BINNER POOL (₹)", kpis.get("binner_pool", 0), RED, INR_FMT),
    ]
    ws.row_dimensions[4].height = 20
    ws.row_dimensions[5].height = 28
    for i, (label, val, color, fmt) in enumerate(cards):
        c_start = i * 2 + 1
        c_end = c_start + 1
        ls = get_column_letter(c_start)
        le = get_column_letter(c_end)
        ws.merge_cells(f"{ls}4:{le}4")
        ws.merge_cells(f"{ls}5:{le}5")
        top = ws.cell(row=4, column=c_start, value=label)
        top.font = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
        top.fill = PatternFill("solid", fgColor=color)
        top.alignment = Alignment(horizontal="center", vertical="center")
        bot = ws.cell(row=5, column=c_start, value=val)
        bot.font = Font(name="Calibri", size=14, bold=True, color=NAVY)
        bot.fill = PatternFill("solid", fgColor="F8FAFC")
        bot.number_format = fmt
        bot.alignment = Alignment(horizontal="center", vertical="center")
        for r in (4, 5):
            for c in (c_start, c_end):
                ws.cell(row=r, column=c).border = CELL_BORDER

    # Secondary Metrics Strip (Row 7)
    ws.row_dimensions[6].height = 8
    ws.row_dimensions[7].height = 22
    secondary = [
        ("WMS Pick Qty", kpis.get("wms_pick", 0), INT_FMT),
        ("WMS Billed Qty", kpis.get("wms_billed", 0), INT_FMT),
        ("Fill Rate %", kpis.get("ff_ratio", 0.0), PCT_FMT),
        ("Working Days", kpis.get("working_days", 0), INT_FMT),
        ("Date Basis", str(cfg.get("DATE_BASIS", "Ticket Entry")), "@"),
    ]
    for i, (lbl, val, fmt) in enumerate(secondary):
        c_lbl = i * 2 + 1
        c_val = c_lbl + 1
        cl = ws.cell(row=7, column=c_lbl, value=lbl)
        cl.font = Font(name="Calibri", size=9, bold=True, color="475569")
        cl.fill = PatternFill("solid", fgColor="E2E8F0")
        cl.alignment = Alignment(horizontal="center", vertical="center")
        cl.border = CELL_BORDER
        cv = ws.cell(row=7, column=c_val, value=val)
        cv.font = Font(name="Calibri", size=10, bold=True, color=NAVY)
        cv.fill = WHITE_FILL
        cv.number_format = fmt
        cv.alignment = Alignment(horizontal="center", vertical="center")
        cv.border = CELL_BORDER

    # Daily Summary Table starting Row 9
    ws.row_dimensions[8].height = 10
    ws.merge_cells("A9:J9")
    sh = ws.cell(row=9, column=1, value="Daily Warehouse Volume & Incentive Summary")
    sh.font = SECTION_FONT
    sh.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[9].height = 22

    ov_cols: List[ColSpec] = [
        ("Date", "date", "center", 13),
        ("Month", "month", "center", 11),
        ("WMS Pick Qty", "wms_pick", "int", 14),
        ("WMS Billed Qty", "wms_billed", "int", 14),
        ("Fill Rate %", "ff_ratio", "pct", 12),
        ("Picker (₹)", "picker_inr", "inr", 13),
        ("Checker (₹)", "checker_inr", "inr", 13),
        ("Helper (₹)", "helper_inr", "inr", 13),
        ("Binner (₹)", "binner_inr", "inr", 13),
        ("Total Pool (₹)", "total_inr", "inr", 15),
    ]

    header_row = 10
    ws.row_dimensions[header_row].height = 25
    for c_idx, (label, _key, kind, width) in enumerate(ov_cols, start=1):
        cell = ws.cell(row=header_row, column=c_idx, value=label)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.border = HEADER_BORDER
        cell.alignment = Alignment(
            horizontal="right" if kind in ("int", "inr", "pct") else "center",
            vertical="center",
        )
        ws.column_dimensions[get_column_letter(c_idx)].width = width

    data_start = 11
    for idx, rec in enumerate(daily_totals):
        r_idx = data_start + idx
        ws.row_dimensions[r_idx].height = 20
        row_fill = ALT_FILL if idx % 2 == 1 else WHITE_FILL
        for c_idx, (_label, key, kind, _w) in enumerate(ov_cols, start=1):
            cell = ws.cell(row=r_idx, column=c_idx, value=rec.get(key, ""))
            cell.border = CELL_BORDER
            cell.fill = row_fill
            cell.font = DATA_FONT
            if kind == "inr":
                cell.number_format = INR_FMT
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif kind == "int":
                cell.number_format = INT_FMT
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif kind == "pct":
                cell.number_format = PCT_FMT
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="center", vertical="center")

    if daily_totals:
        data_end = data_start + len(daily_totals) - 1
        total_row = data_end + 1
        ws.row_dimensions[total_row].height = 23
        for c_idx, (_label, key, kind, _w) in enumerate(ov_cols, start=1):
            cell = ws.cell(row=total_row, column=c_idx)
            cell.fill = TOTAL_FILL
            cell.border = TOTAL_BORDER
            cell.font = TOTAL_FONT
            if c_idx == 1:
                cell.value = f"TOTAL ({len(daily_totals)} days)"
                cell.alignment = Alignment(horizontal="left", vertical="center")
            elif kind in ("int", "inr"):
                col_let = get_column_letter(c_idx)
                cell.value = f"=SUBTOTAL(109,{col_let}{data_start}:{col_let}{data_end})"
                cell.number_format = INR_FMT if kind == "inr" else INT_FMT
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif kind == "pct":
                cell.value = f"=IFERROR(SUBTOTAL(109,D{data_start}:D{data_end})/SUBTOTAL(109,C{data_start}:C{data_end}),0)"
                cell.number_format = PCT_FMT
                cell.alignment = Alignment(horizontal="right", vertical="center")
        ws.auto_filter.ref = f"A{header_row}:J{data_end}"

    ws.freeze_panes = f"A{data_start}"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


# ---------------------------------------------------------------------------
# Standard Column Definitions for Role & Floor Sheets
# ---------------------------------------------------------------------------

ROLE_MONTHLY_COLS: List[ColSpec] = [
    ("Employee Name", "name", "text", 24),
    ("Month", "month", "center", 11),
    ("Floor", "floor", "text", 16),
    ("Tickets", "orders", "int", 10),
    ("Days Worked", "days", "int", 12),
    ("Eligible Days", "elig_days", "int", 12),
    ("Pick Qty", "pick", "int", 12),
    ("Billed Qty", "billed", "int", 12),
    ("Fill Rate %", "ratio", "pct", 11),
    ("Rate (₹)", "rate", "rate", 10),
    ("Gross (₹)", "gross", "inr", 13),
    ("Incentive (₹)", "incentive", "inr", 14),
    ("Status", "status", "status", 18),
]

NEAR_MISS_COLS: List[ColSpec] = [
    ("Date", "date", "center", 12),
    ("Month", "month", "center", 10),
    ("Picker Name", "name", "text", 24),
    ("Floor", "floor", "text", 14),
    ("Pick Qty", "pick", "int", 11),
    ("Billed Qty", "billed", "int", 11),
    ("Fill Rate %", "ratio", "pct", 11),
    ("Reason", "reason", "status", 16),
    ("Qty Gap", "gap_qty", "int", 10),
    ("FF% Gap", "gap_ff_pct", "rate", 10),
    ("Potential (₹)", "potential_inr", "inr", 13),
]

DAY_FLOOR_COLS: List[ColSpec] = [
    ("Date", "date", "center", 12),
    ("Floor", "floor", "text", 16),
    ("WMS Pick", "wms_pick", "int", 11),
    ("WMS Billed", "wms_billed", "int", 11),
    ("WMS FF%", "wms_ff_ratio", "pct", 10),
    ("Floor Pick", "floor_pick", "int", 11),
    ("Floor Billed", "floor_billed", "int", 12),
    ("Rate (₹)", "rate", "rate", 10),
    ("Min Qty", "min_qty", "int", 10),
    ("Pool (₹)", "floor_pool", "inr", 12),
    ("Binners", "binners_count", "int", 9),
    ("Per Binner (₹)", "per_binner_inr", "inr", 14),
    ("Status", "status", "status", 16),
]

FLOOR_POOL_COLS: List[ColSpec] = [
    ("Floor", "floor", "text", 18),
    ("Rate (₹)", "rate", "rate", 10),
    ("Min Qty", "min_qty", "int", 10),
    ("Share %", "share_pct", "rate", 10),
    ("Binners", "binners_count", "int", 9),
    ("Assigned Names", "binners", "text", 28),
    ("Days", "working_days", "int", 9),
    ("Eligible Days", "elig_days", "int", 13),
    ("Pick Qty", "pick_qty", "int", 12),
    ("Billed Qty", "billed_qty", "int", 12),
    ("Total Pool (₹)", "pool_inr", "inr", 14),
]

BINNER_SPLIT_COLS: List[ColSpec] = [
    ("Floor", "floor", "text", 16),
    ("Binner Name", "binner_name", "text", 24),
    ("Month", "month", "center", 11),
    ("Days", "days", "int", 9),
    ("Eligible Days", "elig_days", "int", 13),
    ("Floor Billed", "floor_billed", "int", 13),
    ("Equal Split Payout (₹)", "total_share_inr", "inr", 20),
    ("Status", "status", "status", 15),
]


# ---------------------------------------------------------------------------
# Public Export Builders
# ---------------------------------------------------------------------------

def build_full_workbook(
    period_label: str,
    kpis: Dict[str, Any],
    daily_totals: Sequence[Dict[str, Any]],
    monthly_rows: Sequence[Dict[str, Any]],
    near_miss: Sequence[Dict[str, Any]],
    day_floor_status: Sequence[Dict[str, Any]],
    floor_pool_summary: Sequence[Dict[str, Any]],
    binner_split_summary: Sequence[Dict[str, Any]],
    cfg: Dict[str, Any],
) -> bytes:
    """Build the complete 9-sheet executive Excel workbook and return raw bytes."""
    wb = Workbook()

    # 1. Overview
    ws_ov = wb.active
    ws_ov.title = "Overview"
    _build_overview_sheet(ws_ov, period_label, kpis, daily_totals, cfg)

    # 2-5. Role sheets
    for sheet_name, role in [
        ("Pickers", "Picker"),
        ("Checkers", "Checker"),
        ("Helpers", "Helper"),
        ("Binners", "Binner"),
    ]:
        ws = wb.create_sheet(title=sheet_name)
        r_rows = [r for r in monthly_rows if r.get("role") == role]
        _populate_table_sheet(
            ws,
            f"{sheet_name.upper()} — MONTHLY INCENTIVE PAYOUT",
            period_label,
            ROLE_MONTHLY_COLS,
            r_rows,
        )

    # 6. Near Miss
    ws_nm = wb.create_sheet(title="Near Miss")
    _populate_table_sheet(
        ws_nm,
        "NEAR-MISS COACHING LIST (TOP 40 PICKERS)",
        period_label,
        NEAR_MISS_COLS,
        near_miss,
        skip_subtotal_keys=("gap_ff_pct",),
    )

    # 7. Day & Floor Status
    ws_df = wb.create_sheet(title="Day & Floor Status")
    _populate_table_sheet(
        ws_df,
        "DAY-WISE & FLOOR-WISE POOL STATUS",
        period_label,
        DAY_FLOOR_COLS,
        day_floor_status,
        skip_subtotal_keys=("rate", "min_qty", "binners_count", "wms_pick", "wms_billed"),
    )

    # 8. Floor Pool
    ws_fp = wb.create_sheet(title="Floor Pool")
    _populate_table_sheet(
        ws_fp,
        "FLOOR-WISE POOL SUMMARY",
        period_label,
        FLOOR_POOL_COLS,
        floor_pool_summary,
        skip_subtotal_keys=("rate", "min_qty", "share_pct", "working_days", "elig_days"),
    )

    # 9. Binner Split
    ws_bs = wb.create_sheet(title="Binner Split")
    _populate_table_sheet(
        ws_bs,
        "BINNER FLOOR-WISE EQUAL SPLIT SUMMARY",
        period_label,
        BINNER_SPLIT_COLS,
        binner_split_summary,
        skip_subtotal_keys=("days", "elig_days"),
    )

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out.getvalue()


def build_single_sheet_excel(
    sheet_name: str,
    title: str,
    period_label: str,
    col_specs: Sequence[ColSpec],
    rows: Sequence[Dict[str, Any]],
    skip_subtotal_keys: Sequence[str] = ("rate", "min_qty", "num_binners", "binners_count", "gap_ff_pct"),
) -> bytes:
    """Build a styled single-sheet .xlsx download for any individual dashboard table."""
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name[:31]
    _populate_table_sheet(
        ws,
        title,
        period_label,
        col_specs,
        rows,
        skip_subtotal_keys=skip_subtotal_keys,
    )
    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out.getvalue()
