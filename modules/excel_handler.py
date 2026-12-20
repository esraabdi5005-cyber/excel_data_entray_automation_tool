"""Excel and CSV file loading utilities using Pandas, OpenPyXL, and pathlib."""

from __future__ import annotations

from dataclasses import dataclass, field
from io import BytesIO
from pathlib import Path
from typing import BinaryIO
import zipfile

import openpyxl
import pandas as pd

STANDARD_COLUMNS: list[str] = [
    "Full Name",
    "Email Address",
    "Phone Number",
    "Department",
    "Job Position",
    "Registration Date",
]

REQUIRED_COLUMNS: list[str] = [
    "Full Name",
    "Email Address",
    "Phone Number",
    "Department",
    "Job Position",
    "Registration Date",
]

DEFAULT_DEPARTMENTS: list[str] = [
    "Engineering",
    "Product",
    "Human Resources",
    "Finance",
    "Marketing",
    "Operations",
    "Sales",
    "Customer Success",
]

DEFAULT_SHEET_NAME = "Employees"
SUPPORTED_EXCEL_EXTENSIONS = {".xlsx", ".xls"}


class ExcelLoadError(Exception):
    """Raised when an Excel or CSV file cannot be read or parsed."""


@dataclass
class WorkbookData:
    """In-memory representation of an imported Excel workbook."""

    filename: str
    extension: str
    sheets: dict[str, pd.DataFrame] = field(default_factory=dict)

    @property
    def sheet_names(self) -> list[str]:
        return list(self.sheets.keys())


def _read_raw_bytes(
    file_source: Path | str | bytes | BinaryIO,
    filename: str | None = None,
) -> tuple[bytes, str]:
    """Read raw bytes and resolve a safe filename from a Path or file-like object."""
    if isinstance(file_source, (str, Path)):
        path = Path(file_source)
        if not path.exists():
            raise ExcelLoadError(f"File not found: '{path}'.")
        if not path.is_file():
            raise ExcelLoadError(f"Path is not a file: '{path}'.")
        return path.read_bytes(), filename or path.name

    if isinstance(file_source, bytes):
        return file_source, filename or "uploaded_workbook.xlsx"

    if hasattr(file_source, "getvalue"):
        raw = file_source.getvalue()
        resolved_name = filename or getattr(file_source, "name", "uploaded_workbook.xlsx")
        return raw, resolved_name

    if hasattr(file_source, "read"):
        if hasattr(file_source, "seek"):
            file_source.seek(0)
        raw = file_source.read()
        resolved_name = filename or getattr(file_source, "name", "uploaded_workbook.xlsx")
        return raw, resolved_name

    raise ExcelLoadError("Unsupported file input type.")


def _normalize_sheet_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    """Clean column headers, remove all-empty rows, and normalize date/string columns."""
    if df is None or df.empty and len(df.columns) == 0:
        return pd.DataFrame()

    cleaned = df.copy()
    # Drop completely unnamed empty index columns created by extra Excel formatting
    unnamed_empty = [
        col
        for col in cleaned.columns
        if str(col).startswith("Unnamed:") and cleaned[col].isna().all()
    ]
    if unnamed_empty:
        cleaned = cleaned.drop(columns=unnamed_empty)

    cleaned.columns = [str(col).strip() for col in cleaned.columns]

    # Drop rows where every cell is NaN or whitespace
    if not cleaned.empty:
        non_empty_mask = cleaned.apply(
            lambda row: any(
                pd.notna(val) and str(val).strip() != "" for val in row
            ),
            axis=1,
        )
        cleaned = cleaned.loc[non_empty_mask].reset_index(drop=True)

    # Normalize datetime-like columns to ISO YYYY-MM-DD strings for clean UI & validation
    for col in cleaned.columns:
        if pd.api.types.is_datetime64_any_dtype(cleaned[col]):
            cleaned[col] = cleaned[col].dt.strftime("%Y-%m-%d").fillna("")
        elif "date" in col.lower() and not cleaned.empty:
            cleaned[col] = cleaned[col].apply(_format_date_cell)
        else:
            cleaned[col] = cleaned[col].apply(
                lambda val: "" if pd.isna(val) else str(val).strip()
            )

    return cleaned


def _format_date_cell(value: object) -> str:
    """Convert Excel date/timestamp objects to YYYY-MM-DD strings without failing on invalid text."""
    if pd.isna(value):
        return ""
    if hasattr(value, "strftime"):
        return value.strftime("%Y-%m-%d")
    text = str(value).strip()
    if not text:
        return ""
    # Strip trailing 00:00:00 from stringified timestamps
    if text.endswith(" 00:00:00"):
        text = text[:-9].strip()
    return text


def load_excel_workbook(
    file_source: Path | str | bytes | BinaryIO,
    filename: str | None = None,
) -> WorkbookData:
    """Load an .xlsx or .xls workbook into a dictionary of cleaned DataFrames.

    Raises ExcelLoadError on missing, empty, unsupported, or corrupted workbooks.
    """
    raw_bytes, resolved_name = _read_raw_bytes(file_source, filename)
    extension = Path(resolved_name).suffix.lower()

    if extension not in SUPPORTED_EXCEL_EXTENSIONS:
        raise ExcelLoadError(
            f"Unsupported file format '{extension or 'unknown'}'. Please upload an .xlsx or .xls file."
        )

    if not raw_bytes:
        raise ExcelLoadError(f"The file '{resolved_name}' is empty (0 bytes).")

    engine = "openpyxl" if extension == ".xlsx" else "xlrd"
    buffer = BytesIO(raw_bytes)

    try:
        excel_file = pd.ExcelFile(buffer, engine=engine)
    except (zipfile.BadZipFile, ValueError, OSError, ImportError) as exc:
        raise ExcelLoadError(
            f"Could not open '{resolved_name}'. The file may be corrupted or not a valid {extension} workbook ({exc})."
        ) from exc
    except Exception as exc:  # noqa: BLE001 - wrap xlrd/openpyxl format errors cleanly
        raise ExcelLoadError(
            f"Failed to read '{resolved_name}' as an Excel file: {exc}"
        ) from exc

    if not excel_file.sheet_names:
        raise ExcelLoadError(f"The workbook '{resolved_name}' contains no worksheets.")

    sheets: dict[str, pd.DataFrame] = {}
    for sheet_name in excel_file.sheet_names:
        try:
            raw_df = pd.read_excel(excel_file, sheet_name=sheet_name, dtype=object)
        except Exception as exc:  # noqa: BLE001
            raise ExcelLoadError(
                f"Failed to parse worksheet '{sheet_name}' in '{resolved_name}': {exc}"
            ) from exc
        sheets[sheet_name] = _normalize_sheet_dataframe(raw_df)

    return WorkbookData(filename=resolved_name, extension=extension, sheets=sheets)


def load_csv_file(
    file_source: Path | str | bytes | BinaryIO,
    filename: str | None = None,
) -> pd.DataFrame:
    """Load a CSV file into a cleaned DataFrame with UTF-8/Latin-1 fallback."""
    raw_bytes, resolved_name = _read_raw_bytes(file_source, filename)
    extension = Path(resolved_name).suffix.lower()

    if extension and extension != ".csv":
        raise ExcelLoadError(
            f"Unsupported bulk import file '{extension}'. Please upload a .csv file."
        )

    if not raw_bytes.strip():
        raise ExcelLoadError(f"The CSV file '{resolved_name}' is empty.")

    last_error: Exception | None = None
    for encoding in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            df = pd.read_csv(BytesIO(raw_bytes), encoding=encoding, dtype=object)
            normalized = _normalize_sheet_dataframe(df)
            if normalized.empty and len(normalized.columns) == 0:
                raise ExcelLoadError(f"The CSV file '{resolved_name}' has no columns or rows.")
            return normalized
        except UnicodeDecodeError as exc:
            last_error = exc
        except pd.errors.EmptyDataError as exc:
            raise ExcelLoadError(f"The CSV file '{resolved_name}' contains no data.") from exc
        except Exception as exc:  # noqa: BLE001
            raise ExcelLoadError(f"Could not parse CSV file '{resolved_name}': {exc}") from exc

    raise ExcelLoadError(
        f"Could not decode CSV file '{resolved_name}' with supported encodings: {last_error}"
    )


def create_template_workbook_bytes(
    columns: list[str] | None = None,
    sheet_name: str = DEFAULT_SHEET_NAME,
) -> bytes:
    """Generate a blank .xlsx template workbook with standard employee headers."""
    cols = columns or STANDARD_COLUMNS
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_name
    ws.append(cols)
    out = BytesIO()
    wb.save(out)
    return out.getvalue()
