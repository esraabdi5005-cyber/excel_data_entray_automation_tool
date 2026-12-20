"""Professional Excel export utilities powered by OpenPyXL and pathlib."""

from __future__ import annotations

from datetime import datetime
from io import BytesIO
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd

from .data_validator import parse_date_value

HEADER_FILL = PatternFill(start_color="1B7A43", end_color="1B7A43", fill_type="solid")
ZEBRA_FILL = PatternFill(start_color="F4FAF6", end_color="F4FAF6", fill_type="solid")
WHITE_FILL = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
BODY_FONT = Font(name="Calibri", size=11, bold=False, color="14261C")

THIN_BORDER_SIDE = Side(border_style="thin", color="D5E5DB")
HEADER_BOTTOM_SIDE = Side(border_style="medium", color="145C32")

CELL_BORDER = Border(
    left=THIN_BORDER_SIDE,
    right=THIN_BORDER_SIDE,
    top=THIN_BORDER_SIDE,
    bottom=THIN_BORDER_SIDE,
)
HEADER_BORDER = Border(
    left=THIN_BORDER_SIDE,
    right=THIN_BORDER_SIDE,
    top=THIN_BORDER_SIDE,
    bottom=HEADER_BOTTOM_SIDE,
)


class ExcelExportError(Exception):
    """Raised when exporting an Excel workbook fails."""


def build_safe_export_path(
    original_filename: str,
    output_dir: Path | str = Path("exports"),
    suffix_tag: str = "updated",
) -> Path:
    """Create a collision-free output Path so the original file is never overwritten."""
    target_dir = Path(output_dir)
    target_dir.mkdir(parents=True, exist_ok=True)

    stem = Path(original_filename).stem or "workbook"
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    candidate = target_dir / f"{stem}_{suffix_tag}_{timestamp}.xlsx"

    counter = 1
    while candidate.exists():
        candidate = target_dir / f"{stem}_{suffix_tag}_{timestamp}_{counter}.xlsx"
        counter += 1
    return candidate


def _is_date_column(column_name: str, date_columns: set[str] | None = None) -> bool:
    """Determine if a column should be formatted as an Excel date."""
    if date_columns and column_name in date_columns:
        return True
    return "date" in column_name.lower()


def _write_formatted_sheet(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    df: pd.DataFrame,
    date_columns: set[str] | None = None,
) -> None:
    """Populate an OpenPyXL worksheet with headers, rows, dates, widths, and filters."""
    if df is None or len(df.columns) == 0:
        return

    columns = [str(col) for col in df.columns]

    # Header row
    ws.append(columns)
    ws.row_dimensions[1].height = 28
    for col_idx in range(1, len(columns) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="left", vertical="center")
        cell.border = HEADER_BORDER

    # Data rows
    for row_offset, (_, row) in enumerate(df.iterrows(), start=2):
        ws.row_dimensions[row_offset].height = 22
        row_fill = ZEBRA_FILL if row_offset % 2 == 1 else WHITE_FILL

        for col_idx, col_name in enumerate(columns, start=1):
            raw_val = row[col_name]
            cell = ws.cell(row=row_offset, column=col_idx)
            cell.font = BODY_FONT
            cell.fill = row_fill
            cell.border = CELL_BORDER

            if _is_date_column(col_name, date_columns):
                parsed_date = parse_date_value(raw_val)
                if parsed_date is not None:
                    cell.value = parsed_date
                    cell.number_format = "yyyy-mm-dd"
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    continue

            cell.value = "" if pd.isna(raw_val) else str(raw_val)
            cell.alignment = Alignment(horizontal="left", vertical="center")

    # Auto-fit column widths with safe bounds
    for col_idx, col_name in enumerate(columns, start=1):
        max_len = len(col_name)
        if not df.empty:
            for val in df[col_name].tolist():
                val_len = 0 if pd.isna(val) else len(str(val))
                if val_len > max_len:
                    max_len = val_len
        adjusted_width = min(max(max_len + 5, 14), 45)
        ws.column_dimensions[get_column_letter(col_idx)].width = adjusted_width

    # Enable header AutoFilter and freeze header row
    last_col_letter = get_column_letter(len(columns))
    last_row_num = max(len(df) + 1, 1)
    ws.auto_filter.ref = f"A1:{last_col_letter}{last_row_num}"
    ws.freeze_panes = "A2"


def export_workbook_to_bytes(
    sheets: dict[str, pd.DataFrame],
    date_columns: set[str] | None = None,
) -> bytes:
    """Serialize all worksheets into a professionally styled .xlsx byte stream."""
    if not sheets:
        raise ExcelExportError("Cannot export an empty workbook with no worksheets.")

    wb = openpyxl.Workbook()
    default_sheet = wb.active

    for idx, (sheet_name, df) in enumerate(sheets.items()):
        safe_title = str(sheet_name)[:31] or f"Sheet{idx + 1}"
        ws = default_sheet if idx == 0 else wb.create_sheet(title=safe_title)
        ws.title = safe_title
        _write_formatted_sheet(ws, df, date_columns=date_columns)

    output = BytesIO()
    try:
        wb.save(output)
    except Exception as exc:  # noqa: BLE001
        raise ExcelExportError(f"Failed to serialize workbook: {exc}") from exc
    return output.getvalue()


def export_workbook_to_file(
    sheets: dict[str, pd.DataFrame],
    output_path: Path | str,
    date_columns: set[str] | None = None,
) -> Path:
    """Write a styled .xlsx workbook to output_path using pathlib."""
    target = Path(output_path)
    target.parent.mkdir(parents=True, exist_ok=True)
    workbook_bytes = export_workbook_to_bytes(sheets, date_columns=date_columns)
    target.write_bytes(workbook_bytes)
    return target
