"""Single-record and bulk CSV data entry orchestration."""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any

import pandas as pd

from .data_validator import (
    BatchValidationReport,
    RecordValidationResult,
    normalize_email,
    validate_dataframe,
    validate_record,
)
from .excel_handler import REQUIRED_COLUMNS


class ColumnMappingError(Exception):
    """Raised when CSV-to-Excel column mappings are incomplete or invalid."""


@dataclass
class SingleEntryResult:
    """Outcome of attempting to insert a single record into a worksheet."""

    success: bool
    updated_df: pd.DataFrame
    validation: RecordValidationResult
    message: str


@dataclass
class BulkImportResult:
    """Outcome of validating and importing mapped bulk records."""

    updated_df: pd.DataFrame
    report: BatchValidationReport
    existing_count: int
    added_count: int
    duplicate_count: int
    invalid_count: int
    total_after_count: int


@dataclass
class ActivitySummary:
    """Session-level metrics for worksheet record activity."""

    initial_records: int
    added_records: int = 0
    duplicate_records: int = 0
    invalid_records: int = 0

    @property
    def total_records(self) -> int:
        return self.initial_records + self.added_records


def _align_record_to_columns(
    record: dict[str, Any],
    columns: list[str],
) -> dict[str, Any]:
    """Build a row dict matching the target worksheet column order."""
    return {col: record.get(col, "") for col in columns}


def insert_single_record(
    existing_df: pd.DataFrame,
    record: dict[str, Any],
    email_col: str | None = "Email Address",
    required_cols: list[str] | None = None,
    phone_col: str | None = "Phone Number",
    date_cols: list[str] | None = None,
) -> SingleEntryResult:
    """Validate a single record and append it to existing_df if valid and non-duplicate."""
    target_columns = (
        list(existing_df.columns)
        if existing_df is not None and len(existing_df.columns) > 0
        else list(record.keys())
    )
    active_required = (
        required_cols
        if required_cols is not None
        else [col for col in REQUIRED_COLUMNS if col in target_columns]
    )

    existing_emails: set[str] = set()
    if (
        existing_df is not None
        and not existing_df.empty
        and email_col
        and email_col in existing_df.columns
    ):
        existing_emails = {
            norm
            for val in existing_df[email_col].tolist()
            if (norm := normalize_email(val))
        }

    validation = validate_record(
        record=record,
        existing_emails=existing_emails,
        required_cols=active_required,
        email_col=email_col if email_col in target_columns else None,
        phone_col=phone_col if phone_col and phone_col in target_columns else None,
        date_cols=date_cols,
        row_number=1,
    )

    if not validation.is_valid:
        return SingleEntryResult(
            success=False,
            updated_df=existing_df.copy(),
            validation=validation,
            message=validation.error_summary,
        )

    aligned_row = _align_record_to_columns(validation.normalized_record, target_columns)
    new_row_df = pd.DataFrame([aligned_row], columns=target_columns)

    if existing_df is None or existing_df.empty and len(existing_df.columns) == 0:
        updated_df = new_row_df
    else:
        updated_df = pd.concat([existing_df, new_row_df], ignore_index=True)

    return SingleEntryResult(
        success=True,
        updated_df=updated_df,
        validation=validation,
        message="Record validated and added successfully.",
    )


def map_csv_columns(
    csv_df: pd.DataFrame,
    column_mapping: dict[str, str | None],
    target_columns: list[str],
    required_target_cols: list[str] | None = None,
) -> pd.DataFrame:
    """Map CSV columns onto target Excel worksheet columns.

    `column_mapping` maps `{target_excel_column: csv_source_column_or_None}`.
    """
    if csv_df is None or csv_df.empty:
        raise ColumnMappingError("The uploaded CSV contains no data rows to map.")

    if not target_columns:
        raise ColumnMappingError("The selected Excel worksheet has no target columns.")

    req_cols = (
        required_target_cols
        if required_target_cols is not None
        else [col for col in REQUIRED_COLUMNS if col in target_columns]
    )

    # Validate mapping integrity
    used_sources: dict[str, str] = {}
    for target_col in target_columns:
        src_col = column_mapping.get(target_col)
        if not src_col:
            if target_col in req_cols:
                raise ColumnMappingError(
                    f"Required Excel column '{target_col}' is not mapped to any CSV column."
                )
            continue

        if src_col not in csv_df.columns:
            raise ColumnMappingError(
                f"Mapped CSV column '{src_col}' for '{target_col}' does not exist in the CSV file."
            )

        if src_col in used_sources:
            raise ColumnMappingError(
                f"CSV column '{src_col}' cannot be mapped to both '{used_sources[src_col]}' and '{target_col}'."
            )
        used_sources[src_col] = target_col

    mapped_data: dict[str, pd.Series] = {}
    for target_col in target_columns:
        src_col = column_mapping.get(target_col)
        if src_col:
            mapped_data[target_col] = csv_df[src_col].reset_index(drop=True)
        else:
            mapped_data[target_col] = pd.Series([""] * len(csv_df), dtype=object)

    return pd.DataFrame(mapped_data, columns=target_columns)


def import_bulk_records(
    existing_df: pd.DataFrame,
    mapped_df: pd.DataFrame,
    email_col: str | None = "Email Address",
    required_cols: list[str] | None = None,
    phone_col: str | None = "Phone Number",
    date_cols: list[str] | None = None,
    commit_valid: bool = True,
) -> BulkImportResult:
    """Validate mapped bulk records and optionally append valid rows to existing_df."""
    existing_count = len(existing_df) if existing_df is not None else 0
    target_columns = (
        list(existing_df.columns)
        if existing_df is not None and len(existing_df.columns) > 0
        else list(mapped_df.columns)
    )
    active_required = (
        required_cols
        if required_cols is not None
        else [col for col in REQUIRED_COLUMNS if col in target_columns]
    )

    report = validate_dataframe(
        incoming_df=mapped_df,
        existing_df=existing_df,
        email_col=email_col if email_col and email_col in target_columns else None,
        required_cols=active_required,
        phone_col=phone_col if phone_col and phone_col in target_columns else None,
        date_cols=date_cols,
    )

    if commit_valid and report.valid_count > 0:
        aligned_valid = report.valid_df.reindex(columns=target_columns, fill_value="")
        if existing_df is None or (existing_df.empty and len(existing_df.columns) == 0):
            updated_df = aligned_valid.reset_index(drop=True)
        else:
            updated_df = pd.concat([existing_df, aligned_valid], ignore_index=True)
        added_count = report.valid_count
    else:
        updated_df = existing_df.copy() if existing_df is not None else pd.DataFrame(columns=target_columns)
        added_count = 0

    return BulkImportResult(
        updated_df=updated_df,
        report=report,
        existing_count=existing_count,
        added_count=added_count,
        duplicate_count=report.duplicate_count,
        invalid_count=report.invalid_count,
        total_after_count=len(updated_df),
    )
