"""Validation utilities for employee and tabular Excel records."""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime
import re
from typing import Any

import pandas as pd

from .excel_handler import REQUIRED_COLUMNS

EMAIL_REGEX = re.compile(r"^[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}$")
PHONE_ALLOWED_REGEX = re.compile(r"^[+\d\s().\-]{7,25}$")

DATE_INPUT_FORMATS = (
    "%Y-%m-%d",
    "%m/%d/%Y",
    "%d/%m/%Y",
    "%Y/%m/%d",
    "%d-%m-%Y",
    "%m-%d-%Y",
    "%b %d, %Y",
    "%B %d, %Y",
)


@dataclass(frozen=True)
class ValidationIssue:
    """Single validation failure for a specific row and field."""

    row_number: int
    field: str
    issue_type: str  # "missing" | "invalid_format" | "duplicate"
    message: str
    identifier: str = ""


@dataclass
class RecordValidationResult:
    """Validation outcome for a single record."""

    row_number: int
    is_valid: bool
    is_duplicate: bool
    issues: list[ValidationIssue] = field(default_factory=list)
    normalized_record: dict[str, Any] = field(default_factory=dict)

    @property
    def status(self) -> str:
        if self.is_valid:
            return "valid"
        if self.is_duplicate and all(i.issue_type == "duplicate" for i in self.issues):
            return "duplicate"
        return "invalid"

    @property
    def error_summary(self) -> str:
        return "; ".join(issue.message for issue in self.issues)


@dataclass
class BatchValidationReport:
    """Validation summary and segmented DataFrames for a batch of records."""

    total_checked: int
    valid_df: pd.DataFrame
    duplicate_df: pd.DataFrame
    invalid_df: pd.DataFrame
    issues: list[ValidationIssue] = field(default_factory=list)

    @property
    def valid_count(self) -> int:
        return len(self.valid_df)

    @property
    def duplicate_count(self) -> int:
        return len(self.duplicate_df)

    @property
    def invalid_count(self) -> int:
        return len(self.invalid_df)

    @property
    def has_errors(self) -> bool:
        return self.duplicate_count > 0 or self.invalid_count > 0


def is_missing(value: Any) -> bool:
    """Return True when a cell or input value is empty, NaN, or null-like."""
    if value is None:
        return True
    try:
        if pd.isna(value):
            return True
    except (TypeError, ValueError):
        pass
    text = str(value).strip()
    return text == "" or text.lower() in {"nan", "none", "null", "nat"}


def normalize_email(email: Any) -> str:
    """Return lowercase, stripped email string, or empty string if missing."""
    if is_missing(email):
        return ""
    return str(email).strip().lower()


def is_valid_email(email: Any) -> bool:
    """Validate email address syntax."""
    if is_missing(email):
        return False
    return bool(EMAIL_REGEX.match(str(email).strip()))


def is_valid_phone(phone: Any) -> bool:
    """Validate phone number contains valid characters and at least 7 digits."""
    if is_missing(phone):
        return False
    text = str(phone).strip()
    if not PHONE_ALLOWED_REGEX.match(text):
        return False
    digits = [ch for ch in text if ch.isdigit()]
    return 7 <= len(digits) <= 15


def parse_date_value(value: Any) -> date | None:
    """Parse common date formats into a datetime.date object, or return None if invalid."""
    if is_missing(value):
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, pd.Timestamp):
        return value.date()

    text = str(value).strip()
    if text.endswith(" 00:00:00"):
        text = text[:-9].strip()

    for fmt in DATE_INPUT_FORMATS:
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def _extract_existing_emails(df: pd.DataFrame | None, email_col: str) -> set[str]:
    """Collect normalized existing email addresses from a DataFrame."""
    if df is None or df.empty or email_col not in df.columns:
        return set()
    return {
        normalized
        for val in df[email_col].tolist()
        if (normalized := normalize_email(val))
    }


def validate_record(
    record: dict[str, Any],
    existing_emails: set[str] | None = None,
    required_cols: list[str] | None = None,
    email_col: str | None = "Email Address",
    phone_col: str | None = "Phone Number",
    date_cols: list[str] | None = None,
    row_number: int = 1,
) -> RecordValidationResult:
    """Validate a single record dictionary against schema, format, and uniqueness rules."""
    req_cols = required_cols if required_cols is not None else REQUIRED_COLUMNS
    active_date_cols = date_cols if date_cols is not None else ["Registration Date"]
    known_emails = existing_emails if existing_emails is not None else set()

    normalized: dict[str, Any] = {}
    for key, val in record.items():
        normalized[key] = "" if is_missing(val) else str(val).strip()

    issues: list[ValidationIssue] = []
    identifier = normalize_email(record.get(email_col)) if email_col else ""

    # 1. Required fields
    for col in req_cols:
        if col in record and is_missing(record.get(col)):
            issues.append(
                ValidationIssue(
                    row_number=row_number,
                    field=col,
                    issue_type="missing",
                    message=f"Missing required field '{col}'",
                    identifier=identifier,
                )
            )
        elif col not in record:
            issues.append(
                ValidationIssue(
                    row_number=row_number,
                    field=col,
                    issue_type="missing",
                    message=f"Missing required column '{col}'",
                    identifier=identifier,
                )
            )

    # 2. Email format & duplicate check
    is_duplicate = False
    if email_col and email_col in record and not is_missing(record.get(email_col)):
        raw_email = str(record.get(email_col)).strip()
        if not is_valid_email(raw_email):
            issues.append(
                ValidationIssue(
                    row_number=row_number,
                    field=email_col,
                    issue_type="invalid_format",
                    message=f"Invalid email format: '{raw_email}'",
                    identifier=raw_email,
                )
            )
        else:
            norm_email = normalize_email(raw_email)
            normalized[email_col] = norm_email
            if norm_email in known_emails:
                is_duplicate = True
                issues.append(
                    ValidationIssue(
                        row_number=row_number,
                        field=email_col,
                        issue_type="duplicate",
                        message=f"Duplicate email address: '{norm_email}'",
                        identifier=norm_email,
                    )
                )

    # 3. Phone format check (when phone column exists and is non-empty)
    if phone_col and phone_col in record and not is_missing(record.get(phone_col)):
        raw_phone = str(record.get(phone_col)).strip()
        if not is_valid_phone(raw_phone):
            issues.append(
                ValidationIssue(
                    row_number=row_number,
                    field=phone_col,
                    issue_type="invalid_format",
                    message=f"Invalid phone number: '{raw_phone}'",
                    identifier=identifier,
                )
            )

    # 4. Date format check & ISO normalization
    for dcol in active_date_cols:
        if dcol in record and not is_missing(record.get(dcol)):
            parsed = parse_date_value(record.get(dcol))
            if parsed is None:
                issues.append(
                    ValidationIssue(
                        row_number=row_number,
                        field=dcol,
                        issue_type="invalid_format",
                        message=f"Invalid date in '{dcol}': '{record.get(dcol)}'",
                        identifier=identifier,
                    )
                )
            else:
                normalized[dcol] = parsed.strftime("%Y-%m-%d")

    return RecordValidationResult(
        row_number=row_number,
        is_valid=len(issues) == 0,
        is_duplicate=is_duplicate,
        issues=issues,
        normalized_record=normalized,
    )


def validate_dataframe(
    incoming_df: pd.DataFrame,
    existing_df: pd.DataFrame | None = None,
    email_col: str | None = "Email Address",
    required_cols: list[str] | None = None,
    phone_col: str | None = "Phone Number",
    date_cols: list[str] | None = None,
) -> BatchValidationReport:
    """Validate every row of incoming_df against existing_df and intra-batch uniqueness."""
    if incoming_df is None or incoming_df.empty:
        empty_cols = list(incoming_df.columns) if incoming_df is not None else []
        return BatchValidationReport(
            total_checked=0,
            valid_df=pd.DataFrame(columns=empty_cols),
            duplicate_df=pd.DataFrame(columns=empty_cols + ["Reason"]),
            invalid_df=pd.DataFrame(columns=empty_cols + ["Error Details"]),
            issues=[],
        )

    columns = list(incoming_df.columns)
    seen_emails = _extract_existing_emails(existing_df, email_col) if email_col else set()

    valid_rows: list[dict[str, Any]] = []
    duplicate_rows: list[dict[str, Any]] = []
    invalid_rows: list[dict[str, Any]] = []
    all_issues: list[ValidationIssue] = []

    for idx, (_, row) in enumerate(incoming_df.iterrows(), start=1):
        record = {col: row[col] for col in columns}
        result = validate_record(
            record=record,
            existing_emails=seen_emails,
            required_cols=required_cols,
            email_col=email_col,
            phone_col=phone_col,
            date_cols=date_cols,
            row_number=idx,
        )
        all_issues.extend(result.issues)

        if result.is_valid:
            valid_rows.append(result.normalized_record)
            if email_col and email_col in result.normalized_record:
                norm_email = normalize_email(result.normalized_record[email_col])
                if norm_email:
                    seen_emails.add(norm_email)
        elif result.status == "duplicate":
            dup_row = dict(result.normalized_record)
            dup_row["Row #"] = idx
            dup_row["Reason"] = result.error_summary
            duplicate_rows.append(dup_row)
        else:
            inv_row = dict(result.normalized_record)
            inv_row["Row #"] = idx
            inv_row["Error Details"] = result.error_summary
            invalid_rows.append(inv_row)

    valid_df = pd.DataFrame(valid_rows, columns=columns) if valid_rows else pd.DataFrame(columns=columns)
    dup_cols = ["Row #"] + columns + ["Reason"]
    inv_cols = ["Row #"] + columns + ["Error Details"]
    duplicate_df = pd.DataFrame(duplicate_rows, columns=dup_cols) if duplicate_rows else pd.DataFrame(columns=dup_cols)
    invalid_df = pd.DataFrame(invalid_rows, columns=inv_cols) if invalid_rows else pd.DataFrame(columns=inv_cols)

    return BatchValidationReport(
        total_checked=len(incoming_df),
        valid_df=valid_df,
        duplicate_df=duplicate_df,
        invalid_df=invalid_df,
        issues=all_issues,
    )


def validate_existing_dataframe(
    df: pd.DataFrame,
    email_col: str | None = "Email Address",
    required_cols: list[str] | None = None,
    phone_col: str | None = "Phone Number",
    date_cols: list[str] | None = None,
) -> BatchValidationReport:
    """Audit an existing worksheet DataFrame for missing values, bad formats, and duplicates."""
    return validate_dataframe(
        incoming_df=df,
        existing_df=None,
        email_col=email_col,
        required_cols=required_cols,
        phone_col=phone_col,
        date_cols=date_cols,
    )
