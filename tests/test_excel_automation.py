"""Automated test suite for Excel Data Entry Automation."""

from __future__ import annotations

from io import BytesIO
from pathlib import Path
import sys

import openpyxl
import pandas as pd
import pytest

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from modules.data_entry import (  # noqa: E402
    ColumnMappingError,
    import_bulk_records,
    insert_single_record,
    map_csv_columns,
)
from modules.data_validator import (  # noqa: E402
    is_valid_email,
    is_valid_phone,
    parse_date_value,
    validate_dataframe,
    validate_existing_dataframe,
    validate_record,
)
from modules.excel_handler import (  # noqa: E402
    STANDARD_COLUMNS,
    ExcelLoadError,
    create_template_workbook_bytes,
    load_csv_file,
    load_excel_workbook,
)
from modules.export_handler import (  # noqa: E402
    build_safe_export_path,
    export_workbook_to_bytes,
    export_workbook_to_file,
)


SAMPLE_EXCEL = PROJECT_ROOT / "sample_data" / "employees.xlsx"
SAMPLE_CSV = PROJECT_ROOT / "sample_data" / "employees.csv"


def test_sample_files_load_and_bulk_import_flow() -> None:
    """Verify sample Excel and CSV load, map, validate, and import expected counts."""
    assert SAMPLE_EXCEL.exists(), "sample_data/employees.xlsx must exist"
    assert SAMPLE_CSV.exists(), "sample_data/employees.csv must exist"

    wb = load_excel_workbook(SAMPLE_EXCEL)
    assert "Employees" in wb.sheet_names
    assert len(wb.sheet_names) >= 2

    employees_df = wb.sheets["Employees"]
    assert len(employees_df) >= 10
    assert list(employees_df.columns) == STANDARD_COLUMNS

    csv_df = load_csv_file(SAMPLE_CSV)
    assert len(csv_df) == 8

    mapping = {col: col for col in STANDARD_COLUMNS}
    mapped = map_csv_columns(csv_df, mapping, STANDARD_COLUMNS)
    result = import_bulk_records(employees_df, mapped, commit_valid=True)

    assert result.existing_count == len(employees_df)
    assert result.added_count == 4
    assert result.duplicate_count == 2
    assert result.invalid_count == 2
    assert result.total_after_count == len(employees_df) + 4


def test_single_record_entry_and_duplicate_prevention() -> None:
    """Verify manual record entry validates fields and blocks duplicate emails."""
    wb = load_excel_workbook(SAMPLE_EXCEL)
    df = wb.sheets["Employees"]

    valid_record = {
        "Full Name": "Tessa Lindqvist",
        "Email Address": "tessa.lindqvist@northstar-ops.example",
        "Phone Number": "+1-555-0188",
        "Department": "Product",
        "Job Position": "Product Manager",
        "Registration Date": "2026-12-10",
    }
    ok_res = insert_single_record(df, valid_record)
    assert ok_res.success is True
    assert len(ok_res.updated_df) == len(df) + 1

    # Duplicate email (case-insensitive) should be rejected
    dup_record = dict(valid_record)
    dup_record["Email Address"] = "  TESSA.LINDQVIST@northstar-ops.example "
    dup_res = insert_single_record(ok_res.updated_df, dup_record)
    assert dup_res.success is False
    assert dup_res.validation.status == "duplicate"
    assert len(dup_res.updated_df) == len(ok_res.updated_df)


def test_validation_rules() -> None:
    """Verify email, phone, date, missing fields, and existing sheet audit."""
    assert is_valid_email("user.name+tag@company.example") is True
    assert is_valid_email("invalid-email") is False
    assert is_valid_phone("+1-555-0199") is True
    assert is_valid_phone("123") is False
    assert parse_date_value("11/18/2026").strftime("%Y-%m-%d") == "2026-11-18"
    assert parse_date_value("not-a-date") is None

    bad_record = {
        "Full Name": "",
        "Email Address": "bad@@domain",
        "Phone Number": "abc",
        "Department": "Engineering",
        "Job Position": "",
        "Registration Date": "bad-date",
    }
    res = validate_record(bad_record)
    assert res.is_valid is False
    assert len(res.issues) >= 4

    audit_df = pd.DataFrame(
        [
            {
                "Full Name": "A",
                "Email Address": "a@example.com",
                "Phone Number": "+1-555-0100",
                "Department": "Sales",
                "Job Position": "Rep",
                "Registration Date": "2026-01-10",
            },
            {
                "Full Name": "A Copy",
                "Email Address": "A@EXAMPLE.COM",
                "Phone Number": "+1-555-0100",
                "Department": "Sales",
                "Job Position": "Rep",
                "Registration Date": "2026-01-11",
            },
        ]
    )
    audit = validate_existing_dataframe(audit_df)
    assert audit.valid_count == 1
    assert audit.duplicate_count == 1


def test_error_handling_corrupted_empty_and_bad_mapping(tmp_path: Path) -> None:
    """Verify graceful errors for corrupted files, empty files, and bad CSV mappings."""
    missing = tmp_path / "missing.xlsx"
    with pytest.raises(ExcelLoadError):
        load_excel_workbook(missing)

    corrupted = tmp_path / "corrupt.xlsx"
    corrupted.write_bytes(b"not-a-real-zip-or-excel-file")
    with pytest.raises(ExcelLoadError):
        load_excel_workbook(corrupted)

    bad_ext = tmp_path / "notes.txt"
    bad_ext.write_text("hello", encoding="utf-8")
    with pytest.raises(ExcelLoadError):
        load_excel_workbook(bad_ext)

    # Empty worksheet with headers only should load cleanly without crashing
    template_bytes = create_template_workbook_bytes()
    wb = load_excel_workbook(template_bytes, filename="blank_template.xlsx")
    assert wb.sheets["Employees"].empty
    assert list(wb.sheets["Employees"].columns) == STANDARD_COLUMNS

    # Incorrect column mapping should raise ColumnMappingError
    csv_df = pd.DataFrame([{"col_a": "Alice", "col_b": "alice@example.com"}])
    with pytest.raises(ColumnMappingError):
        map_csv_columns(
            csv_df,
            {"Full Name": "col_a", "Email Address": "col_a"},
            ["Full Name", "Email Address"],
        )


def test_export_formatting_and_safe_path(tmp_path: Path) -> None:
    """Verify exported workbook applies bold headers, fill, widths, date format, filters, and safe naming."""
    wb = load_excel_workbook(SAMPLE_EXCEL)
    safe_path = build_safe_export_path("employees.xlsx", output_dir=tmp_path)
    assert safe_path.name != "employees.xlsx"
    assert safe_path.parent == tmp_path

    written_path = export_workbook_to_file(
        wb.sheets, output_path=safe_path, date_columns={"Registration Date"}
    )
    assert written_path.exists()

    out_wb = openpyxl.load_workbook(written_path)
    ws = out_wb["Employees"]
    assert ws["A1"].font.bold is True
    assert ws["A1"].fill.start_color.rgb.endswith("1B7A43")
    assert ws.auto_filter.ref is not None
    assert ws.freeze_panes == "A2"
    assert ws.column_dimensions["A"].width >= 14
    assert ws["F2"].number_format == "yyyy-mm-dd"
    assert export_workbook_to_bytes(wb.sheets)


def test_app_helpers_and_multi_sheet_preservation(tmp_path: Path) -> None:
    """Verify app helper functions and that modifying one sheet preserves all others."""
    import app as streamlit_app

    assert streamlit_app._guess_csv_column("Email Address", ["name", "email", "dept"]) == "email"
    assert streamlit_app._guess_csv_column("Department", ["name", "email", "dept"]) == "dept"

    detected = streamlit_app._detect_special_columns(STANDARD_COLUMNS)
    assert detected["email_col"] == "Email Address"
    assert detected["phone_col"] == "Phone Number"
    assert detected["date_cols"] == ["Registration Date"]

    wb = load_excel_workbook(SAMPLE_EXCEL)
    original_contractors = wb.sheets["Contractors"].copy()
    csv_df = load_csv_file(SAMPLE_CSV)
    mapped = map_csv_columns(csv_df, {c: c for c in STANDARD_COLUMNS}, STANDARD_COLUMNS)
    bulk_res = import_bulk_records(wb.sheets["Employees"], mapped, commit_valid=True)
    wb.sheets["Employees"] = bulk_res.updated_df

    out_path = export_workbook_to_file(
        wb.sheets,
        output_path=build_safe_export_path(wb.filename, output_dir=tmp_path),
        date_columns={"Registration Date"},
    )
    reloaded = load_excel_workbook(out_path)
    assert len(reloaded.sheets["Employees"]) == 16
    pd.testing.assert_frame_equal(reloaded.sheets["Contractors"], original_contractors)
