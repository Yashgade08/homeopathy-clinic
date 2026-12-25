"""Professional Excel (.xlsx) report generator using Pandas and OpenPyXL."""

from __future__ import annotations

from datetime import datetime
from io import BytesIO
from typing import Dict

import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

import config
from appointment_manager import EXCEL_COLUMNS

# Clinic brand palette for Excel styling
_FOREST_GREEN = "234236"
_SAGE_TINT = "F2F6F3"
_BORDER_COLOR = "CBD5CE"
_TEXT_DARK = "1E2D27"
_HEADER_TEXT = "FFFFFF"

_STATUS_STYLES: Dict[str, tuple[str, str]] = {
    "Pending": ("FEF3C7", "92400E"),
    "Approved": ("DCFCE7", "166534"),
    "Completed": ("E0F2FE", "075985"),
    "Cancelled": ("FEE2E2", "991B1B"),
}

_FORMULA_PREFIXES = ("=", "+", "-", "@", "\t", "\r")


def _sanitize_cell_value(value):
    """Neutralize spreadsheet formula injection on exported text values."""
    if isinstance(value, str) and value.startswith(_FORMULA_PREFIXES):
        return "'" + value
    return value


def _prepare_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    """Ensure exact column order and formula-safe string cells."""
    if df is None or df.empty:
        return pd.DataFrame(columns=EXCEL_COLUMNS)

    export_df = df.copy()
    for col in EXCEL_COLUMNS:
        if col not in export_df.columns:
            export_df[col] = ""
    export_df = export_df[EXCEL_COLUMNS]

    for col in export_df.columns:
        if col == "Age":
            continue
        export_df[col] = export_df[col].fillna("").map(
            lambda v: _sanitize_cell_value(str(v))
        )
    return export_df


def generate_appointments_excel(
    df: pd.DataFrame,
    report_scope: str = "All Appointments",
) -> bytes:
    """Build a styled Excel workbook (.xlsx) from an appointments DataFrame."""
    export_df = _prepare_dataframe(df)
    buffer = BytesIO()

    thin_side = Side(style="thin", color=_BORDER_COLOR)
    cell_border = Border(
        left=thin_side, right=thin_side, top=thin_side, bottom=thin_side
    )
    header_fill = PatternFill(start_color=_FOREST_GREEN, end_color=_FOREST_GREEN, fill_type="solid")
    zebra_fill = PatternFill(start_color=_SAGE_TINT, end_color=_SAGE_TINT, fill_type="solid")
    white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

    header_font = Font(name="Calibri", size=11, bold=True, color=_HEADER_TEXT)
    body_font = Font(name="Calibri", size=10, color=_TEXT_DARK)
    center_align = Alignment(horizontal="center", vertical="center", wrap_text=False)
    left_wrap_align = Alignment(horizontal="left", vertical="center", wrap_text=True)
    left_align = Alignment(horizontal="left", vertical="center", wrap_text=False)

    min_widths = {
        "Appointment ID": 20,
        "Booking Timestamp": 21,
        "Patient Name": 24,
        "Age": 8,
        "Gender": 14,
        "Mobile Number": 16,
        "Email": 26,
        "Health Concern": 30,
        "Appointment Date": 17,
        "Appointment Time": 26,
        "Visit Type": 14,
        "Additional Notes": 34,
        "Appointment Status": 18,
    }
    max_width = 48

    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        # Sheet 1: Appointments table starting at A1 for clean filtering & Pandas import
        sheet_name = "Appointments"
        export_df.to_excel(writer, index=False, sheet_name=sheet_name)
        ws = writer.sheets[sheet_name]
        ws.views.sheetView[0].showGridLines = True

        num_rows = len(export_df)
        num_cols = len(EXCEL_COLUMNS)
        last_col_letter = get_column_letter(num_cols)

        # Style header row
        ws.row_dimensions[1].height = 28
        for col_idx in range(1, num_cols + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = center_align
            cell.border = cell_border

        # Style data rows
        status_col_idx = EXCEL_COLUMNS.index("Appointment Status") + 1
        mobile_col_idx = EXCEL_COLUMNS.index("Mobile Number") + 1
        wrap_col_indices = {
            EXCEL_COLUMNS.index("Health Concern") + 1,
            EXCEL_COLUMNS.index("Additional Notes") + 1,
        }
        center_col_indices = {
            EXCEL_COLUMNS.index("Appointment ID") + 1,
            EXCEL_COLUMNS.index("Age") + 1,
            EXCEL_COLUMNS.index("Gender") + 1,
            EXCEL_COLUMNS.index("Mobile Number") + 1,
            EXCEL_COLUMNS.index("Appointment Date") + 1,
            EXCEL_COLUMNS.index("Visit Type") + 1,
            status_col_idx,
        }

        for row_idx in range(2, num_rows + 2):
            ws.row_dimensions[row_idx].height = 22
            row_fill = zebra_fill if row_idx % 2 == 1 else white_fill
            for col_idx in range(1, num_cols + 1):
                cell = ws.cell(row=row_idx, column=col_idx)
                cell.font = body_font
                cell.fill = row_fill
                cell.border = cell_border
                if col_idx in wrap_col_indices:
                    cell.alignment = left_wrap_align
                elif col_idx in center_col_indices:
                    cell.alignment = center_align
                else:
                    cell.alignment = left_align

                if col_idx == mobile_col_idx:
                    cell.number_format = "@"

                if col_idx == status_col_idx:
                    status_val = str(cell.value or "")
                    bg_hex, fg_hex = _STATUS_STYLES.get(
                        status_val, ("E5E7EB", "374151")
                    )
                    cell.fill = PatternFill(
                        start_color=bg_hex, end_color=bg_hex, fill_type="solid"
                    )
                    cell.font = Font(
                        name="Calibri", size=10, bold=True, color=fg_hex
                    )

        # Auto-fit column widths with reasonable min/max bounds
        for col_idx, col_name in enumerate(EXCEL_COLUMNS, start=1):
            col_letter = get_column_letter(col_idx)
            measured = len(col_name) + 4
            if not export_df.empty:
                sample_max = export_df[col_name].astype(str).map(len).max()
                measured = max(measured, int(sample_max) + 3)
            width = max(min_widths.get(col_name, 14), min(measured, max_width))
            ws.column_dimensions[col_letter].width = width

        # Freeze header row and enable Excel AutoFilter
        ws.freeze_panes = "A2"
        last_filter_row = max(num_rows + 1, 1)
        ws.auto_filter.ref = f"A1:{last_col_letter}{last_filter_row}"

        # Print setup for crisp PDF / paper export
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0

        # Sheet 2: Executive Summary
        summary_ws = writer.book.create_sheet(title="Report Summary")
        summary_ws.views.sheetView[0].showGridLines = False

        summary_ws.merge_cells("A1:B1")
        title_cell = summary_ws["A1"]
        title_cell.value = f"{config.CLINIC_NAME} — Appointment Report"
        title_cell.fill = header_fill
        title_cell.font = Font(name="Calibri", size=14, bold=True, color=_HEADER_TEXT)
        title_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        summary_ws.row_dimensions[1].height = 34

        generated_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        summary_rows = [
            ("Report Scope", report_scope),
            ("Generated On", generated_at),
            ("Clinic Location", config.LOCATION_FULL),
            ("Total Records Exported", num_rows),
        ]
        for status_name in config.APPOINTMENT_STATUSES:
            count = (
                int((export_df["Appointment Status"] == status_name).sum())
                if not export_df.empty
                else 0
            )
            summary_rows.append((f"Status — {status_name}", count))

        for offset, (label, val) in enumerate(summary_rows, start=3):
            lbl_cell = summary_ws.cell(row=offset, column=1, value=label)
            val_cell = summary_ws.cell(row=offset, column=2, value=val)
            lbl_cell.font = Font(name="Calibri", size=11, bold=True, color=_TEXT_DARK)
            val_cell.font = Font(name="Calibri", size=11, color=_TEXT_DARK)
            lbl_cell.fill = zebra_fill if offset % 2 == 1 else white_fill
            val_cell.fill = zebra_fill if offset % 2 == 1 else white_fill
            lbl_cell.border = cell_border
            val_cell.border = cell_border
            lbl_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            val_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            summary_ws.row_dimensions[offset].height = 24

        summary_ws.merge_cells("A12:B13")
        note_cell = summary_ws["A12"]
        note_cell.value = (
            "Confidential: Contains patient appointment request contact information. "
            "Handle in accordance with clinic privacy practices. Do not commit this file to GitHub."
        )
        note_cell.font = Font(name="Calibri", size=9, italic=True, color="5A6B63")
        note_cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

        summary_ws.column_dimensions["A"].width = 30
        summary_ws.column_dimensions["B"].width = 40

    return buffer.getvalue()
