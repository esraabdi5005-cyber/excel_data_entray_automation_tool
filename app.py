"""Excel Data Entry Automation - Streamlit Application."""

from __future__ import annotations

from datetime import date, datetime
from pathlib import Path
from typing import Any

import pandas as pd
import streamlit as st

from modules.data_entry import (
    ActivitySummary,
    ColumnMappingError,
    import_bulk_records,
    insert_single_record,
    map_csv_columns,
)
from modules.data_validator import validate_existing_dataframe
from modules.excel_handler import (
    DEFAULT_DEPARTMENTS,
    STANDARD_COLUMNS,
    ExcelLoadError,
    WorkbookData,
    create_template_workbook_bytes,
    load_csv_file,
    load_excel_workbook,
)
from modules.export_handler import (
    ExcelExportError,
    build_safe_export_path,
    export_workbook_to_bytes,
    export_workbook_to_file,
)

BASE_DIR = Path(__file__).resolve().parent
SAMPLE_EXCEL_PATH = BASE_DIR / "sample_data" / "employees.xlsx"
SAMPLE_CSV_PATH = BASE_DIR / "sample_data" / "employees.csv"
EXPORTS_DIR = BASE_DIR / "exports"

NAV_PAGES = [
    "Dashboard Overview",
    "Upload Excel File",
    "Manual Data Entry",
    "Bulk CSV Import",
    "Data Validation",
    "Export Workbook",
]

st.set_page_config(
    page_title="Excel Data Entry Automation",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)


def inject_custom_css() -> None:
    """Apply a clean professional white-and-green visual theme."""
    st.markdown(
        """
        <style>
        /* Global white canvas and crisp typography */
        .stApp {
            background-color: #FFFFFF;
            color: #14261C;
        }
        section[data-testid="stSidebar"] {
            background-color: #F2F8F4;
            border-right: 1px solid #D5E5DB;
        }
        /* Top hero banner */
        .app-banner {
            background: linear-gradient(135deg, #145C32 0%, #1B7A43 65%, #249654 100%);
            color: #FFFFFF;
            padding: 1.25rem 1.5rem;
            border-radius: 12px;
            margin-bottom: 1.25rem;
            box-shadow: 0 4px 14px rgba(27, 122, 67, 0.14);
        }
        .app-banner h1 {
            margin: 0;
            font-size: 1.65rem;
            font-weight: 700;
            color: #FFFFFF;
        }
        .app-banner p {
            margin: 0.35rem 0 0 0;
            font-size: 0.95rem;
            color: #E6F4EC;
        }
        /* KPI metric cards */
        .kpi-card {
            background-color: #FFFFFF;
            border: 1px solid #D5E5DB;
            border-top: 4px solid #1B7A43;
            border-radius: 10px;
            padding: 0.95rem 1.1rem;
            box-shadow: 0 2px 6px rgba(20, 38, 28, 0.04);
        }
        .kpi-card.warn {
            border-top-color: #D97706;
        }
        .kpi-card.danger {
            border-top-color: #DC2626;
        }
        .kpi-label {
            font-size: 0.8rem;
            font-weight: 600;
            text-transform: uppercase;
            letter-spacing: 0.04em;
            color: #4A6856;
            margin-bottom: 0.3rem;
        }
        .kpi-value {
            font-size: 1.75rem;
            font-weight: 700;
            color: #14261C;
            line-height: 1.15;
        }
        /* Section containers */
        .section-card {
            background-color: #F8FCF9;
            border: 1px solid #D5E5DB;
            border-radius: 10px;
            padding: 1rem 1.25rem;
            margin-bottom: 1rem;
        }
        /* Primary buttons */
        .stButton > button[kind="primary"],
        .stFormSubmitButton > button,
        .stDownloadButton > button {
            background-color: #1B7A43;
            color: #FFFFFF;
            border: none;
            border-radius: 8px;
            font-weight: 600;
        }
        .stButton > button[kind="primary"]:hover,
        .stFormSubmitButton > button:hover,
        .stDownloadButton > button:hover {
            background-color: #145C32;
            color: #FFFFFF;
        }
        .stButton > button[kind="secondary"] {
            border: 1px solid #1B7A43;
            color: #1B7A43;
            background-color: #FFFFFF;
            border-radius: 8px;
            font-weight: 600;
        }
        .sidebar-badge {
            background-color: #E6F4EC;
            border: 1px solid #B7DEC6;
            border-radius: 8px;
            padding: 0.75rem 0.9rem;
            font-size: 0.88rem;
            color: #14261C;
            margin-top: 0.5rem;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def init_session_state() -> None:
    """Initialize all Streamlit session state keys cleanly."""
    defaults: dict[str, Any] = {
        "workbook": None,
        "selected_sheet": None,
        "initial_row_counts": {},
        "activity_by_sheet": {},
        "activity_log": [],
        "bulk_csv_df": None,
        "bulk_csv_name": None,
        "bulk_preview_result": None,
        "bulk_mapped_df": None,
        "nav_page": "Dashboard Overview",
        "upload_signature": None,
        "csv_upload_signature": None,
    }
    for key, default_val in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = default_val


def _activate_workbook(workbook: WorkbookData) -> None:
    """Store a newly loaded workbook and initialize per-sheet activity counters."""
    st.session_state.workbook = workbook
    st.session_state.selected_sheet = workbook.sheet_names[0]
    st.session_state.initial_row_counts = {
        name: len(df) for name, df in workbook.sheets.items()
    }
    st.session_state.activity_by_sheet = {
        name: ActivitySummary(initial_records=len(df))
        for name, df in workbook.sheets.items()
    }
    st.session_state.bulk_preview_result = None
    st.session_state.bulk_mapped_df = None
    _record_activity_event(
        action="Workbook Loaded",
        worksheet=workbook.sheet_names[0],
        details=f"Loaded '{workbook.filename}' ({len(workbook.sheet_names)} worksheet(s))",
        added=0,
        duplicates=0,
        invalid=0,
    )


def _record_activity_event(
    action: str,
    worksheet: str,
    details: str,
    added: int,
    duplicates: int,
    invalid: int,
) -> None:
    """Append an entry to the session activity log."""
    st.session_state.activity_log.insert(
        0,
        {
            "Timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "Action": action,
            "Worksheet": worksheet,
            "Added": added,
            "Duplicates": duplicates,
            "Invalid": invalid,
            "Details": details,
        },
    )


def _get_active_sheet_df() -> tuple[WorkbookData | None, str | None, pd.DataFrame | None]:
    """Return active (WorkbookData, sheet_name, DataFrame) or Nones if not loaded."""
    wb: WorkbookData | None = st.session_state.workbook
    if wb is None:
        return None, None, None
    sheet_name = st.session_state.selected_sheet
    if not sheet_name or sheet_name not in wb.sheets:
        sheet_name = wb.sheet_names[0]
        st.session_state.selected_sheet = sheet_name
    return wb, sheet_name, wb.sheets[sheet_name]


def _get_activity_summary(sheet_name: str, current_df: pd.DataFrame) -> ActivitySummary:
    """Retrieve or lazily create ActivitySummary for the given worksheet."""
    summaries: dict[str, ActivitySummary] = st.session_state.activity_by_sheet
    if sheet_name not in summaries:
        summaries[sheet_name] = ActivitySummary(initial_records=len(current_df))
    return summaries[sheet_name]


def _detect_special_columns(columns: list[str]) -> dict[str, Any]:
    """Identify email, phone, and date columns flexibly for both standard and custom sheets."""
    email_col = next((c for c in columns if "email" in c.lower()), None)
    phone_col = next((c for c in columns if "phone" in c.lower()), None)
    date_cols = [c for c in columns if "date" in c.lower()]
    required_cols = [c for c in STANDARD_COLUMNS if c in columns]
    if not required_cols:
        required_cols = columns[:1] if columns else []
    return {
        "email_col": email_col,
        "phone_col": phone_col,
        "date_cols": date_cols,
        "required_cols": required_cols,
    }


def _guess_csv_column(target_col: str, csv_columns: list[str]) -> str | None:
    """Heuristically match a target Excel column name to a CSV column name."""
    norm_target = target_col.lower().replace("_", " ").strip()
    for csv_col in csv_columns:
        norm_csv = csv_col.lower().replace("_", " ").strip()
        if norm_csv == norm_target:
            return csv_col

    aliases = {
        "full name": ["name", "employee name", "full_name", "fullname"],
        "email address": ["email", "e-mail", "email_address", "mail"],
        "phone number": ["phone", "telephone", "mobile", "phone_number", "contact"],
        "department": ["dept", "team", "division"],
        "job position": ["position", "title", "role", "job title", "job_position"],
        "registration date": ["reg date", "date", "joined", "hire date", "registration_date"],
    }
    for alias in aliases.get(norm_target, []):
        for csv_col in csv_columns:
            if csv_col.lower().replace("_", " ").strip() == alias:
                return csv_col
    return None


def render_kpi_cards(summary: ActivitySummary, current_count: int) -> None:
    """Render the 5 Activity Summary KPI cards."""
    cols = st.columns(5)
    cards = [
        ("Existing Records", summary.initial_records, ""),
        ("New Records Added", summary.added_records, ""),
        ("Duplicates Detected", summary.duplicate_records, "warn"),
        ("Invalid Records", summary.invalid_records, "danger"),
        ("Total After Import", current_count, ""),
    ]
    for col, (label, value, style_cls) in zip(cols, cards):
        with col:
            st.markdown(
                f"""
                <div class="kpi-card {style_cls}">
                    <div class="kpi-label">{label}</div>
                    <div class="kpi-value">{value}</div>
                </div>
                """,
                unsafe_allow_html=True,
            )


def render_sidebar() -> str:
    """Render navigation sidebar and active workbook context."""
    with st.sidebar:
        st.markdown("## 📊 Excel Automation")
        st.caption("Structured Data Entry, Validation & Export")
        st.divider()

        if "nav_radio" not in st.session_state:
            st.session_state.nav_radio = st.session_state.nav_page

        selected_page = st.radio(
            "Navigation",
            options=NAV_PAGES,
            key="nav_radio",
        )
        st.session_state.nav_page = selected_page

        st.divider()
        wb, sheet_name, df = _get_active_sheet_df()
        if wb is not None and sheet_name is not None and df is not None:
            st.markdown("**Active Workbook**")
            chosen_sheet = st.selectbox(
                "Worksheet",
                options=wb.sheet_names,
                index=wb.sheet_names.index(sheet_name),
                key="sidebar_sheet_selector",
            )
            if chosen_sheet != st.session_state.selected_sheet:
                st.session_state.selected_sheet = chosen_sheet
                st.session_state.bulk_preview_result = None
                st.session_state.bulk_mapped_df = None
                st.rerun()

            summary = _get_activity_summary(chosen_sheet, df)
            st.markdown(
                f"""
                <div class="sidebar-badge">
                    <div><strong>File:</strong> {wb.filename}</div>
                    <div><strong>Rows:</strong> {len(wb.sheets[chosen_sheet])} &nbsp;|&nbsp; <strong>Cols:</strong> {len(wb.sheets[chosen_sheet].columns)}</div>
                    <div><strong>Added this session:</strong> +{summary.added_records}</div>
                </div>
                """,
                unsafe_allow_html=True,
            )
        else:
            st.info("No workbook loaded yet. Upload an Excel file or load the sample dataset.")

    return selected_page


def render_load_sample_or_upload_prompt() -> None:
    """Display helpful onboarding actions when no workbook is loaded."""
    st.markdown(
        """
        <div class="section-card">
            <h3>Get Started</h3>
            <p>Load the bundled sample employee workbook to explore every feature immediately,
            or upload your own <code>.xlsx</code> / <code>.xls</code> spreadsheet.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )
    col1, col2, col3 = st.columns(3)
    with col1:
        if SAMPLE_EXCEL_PATH.exists() and st.button(
            "Load Sample Workbook (employees.xlsx)", type="primary", use_container_width=True
        ):
            try:
                wb = load_excel_workbook(SAMPLE_EXCEL_PATH)
                _activate_workbook(wb)
                st.rerun()
            except ExcelLoadError as exc:
                st.error(str(exc))
    with col2:
        if st.button("Go to Upload Excel File", type="secondary", use_container_width=True):
            st.session_state.nav_page = "Upload Excel File"
            st.session_state.nav_radio = "Upload Excel File"
            st.rerun()
    with col3:
        st.download_button(
            label="Download Blank Excel Template",
            data=create_template_workbook_bytes(),
            file_name="employee_template.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )


def page_dashboard() -> None:
    """Dashboard Overview page."""
    st.markdown(
        """
        <div class="app-banner">
            <h1>Excel Data Entry Automation</h1>
            <p>Import Excel spreadsheets, validate records against business rules, prevent duplicates, and export styled workbooks safely.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    wb, sheet_name, df = _get_active_sheet_df()
    if wb is None or sheet_name is None or df is None:
        render_load_sample_or_upload_prompt()
        return

    summary = _get_activity_summary(sheet_name, df)
    st.subheader(f"Activity Summary — Worksheet: `{sheet_name}`")
    render_kpi_cards(summary, len(df))
    st.write("")

    col_left, col_right = st.columns([1.6, 1.0])
    with col_left:
        st.markdown("#### Current Worksheet Preview")
        if df.empty and len(df.columns) == 0:
            st.warning("This worksheet is currently empty.")
        elif df.empty:
            st.info(f"Worksheet `{sheet_name}` has headers ({', '.join(df.columns)}) and 0 data rows.")
        else:
            st.dataframe(df, use_container_width=True, height=340)

    with col_right:
        st.markdown("#### Records by Department")
        if not df.empty and "Department" in df.columns:
            dept_counts = (
                df["Department"]
                .replace("", "(Unspecified)")
                .value_counts()
                .rename_axis("Department")
                .reset_index(name="Employees")
            )
            st.bar_chart(dept_counts.set_index("Department"), color="#1B7A43", height=260)
        else:
            st.info("Department breakdown appears when a 'Department' column with records is present.")

    st.markdown("#### Recent Session Activity")
    if st.session_state.activity_log:
        log_df = pd.DataFrame(st.session_state.activity_log)
        st.dataframe(log_df, use_container_width=True, hide_index=True)
    else:
        st.caption("No activity recorded yet.")


def page_upload_excel() -> None:
    """Upload Excel File & Worksheet Selection page."""
    st.header("Upload Excel File")
    st.write("Import an `.xlsx` or `.xls` workbook, inspect its worksheets, and choose the active sheet for data entry.")

    col_up, col_sample = st.columns([2.2, 1.0])
    with col_up:
        uploaded_file = st.file_uploader(
            "Choose an Excel workbook (.xlsx or .xls)",
            type=["xlsx", "xls"],
            key="excel_file_uploader",
        )
    with col_sample:
        st.write("")
        st.write("")
        if SAMPLE_EXCEL_PATH.exists() and st.button(
            "Load Sample Workbook", type="secondary", use_container_width=True
        ):
            try:
                wb = load_excel_workbook(SAMPLE_EXCEL_PATH)
                st.session_state.upload_signature = f"sample:{SAMPLE_EXCEL_PATH.name}"
                _activate_workbook(wb)
                st.success(f"Loaded sample workbook '{wb.filename}' with {len(wb.sheet_names)} worksheet(s).")
            except ExcelLoadError as exc:
                st.error(str(exc))

    if uploaded_file is not None:
        signature = f"{uploaded_file.name}:{uploaded_file.size}"
        if st.session_state.upload_signature != signature:
            try:
                wb = load_excel_workbook(uploaded_file, filename=uploaded_file.name)
                st.session_state.upload_signature = signature
                _activate_workbook(wb)
                st.success(f"Successfully loaded '{wb.filename}' ({len(wb.sheet_names)} worksheet(s)).")
            except ExcelLoadError as exc:
                st.error(f"Upload Error: {exc}")

    wb, sheet_name, df = _get_active_sheet_df()
    if wb is None or sheet_name is None or df is None:
        st.info("Upload an Excel file above or load the sample workbook to inspect worksheet contents.")
        return

    st.divider()
    m1, m2, m3 = st.columns(3)
    m1.metric("Loaded File", wb.filename)
    m2.metric("Worksheets Found", len(wb.sheet_names))
    m3.metric("File Format", wb.extension.upper())

    selected = st.selectbox(
        "Select Active Worksheet",
        options=wb.sheet_names,
        index=wb.sheet_names.index(sheet_name),
        key="upload_page_sheet_select",
    )
    if selected != st.session_state.selected_sheet:
        st.session_state.selected_sheet = selected
        st.session_state.bulk_preview_result = None
        st.session_state.bulk_mapped_df = None
        st.rerun()

    active_df = wb.sheets[selected]
    st.subheader(f"Worksheet Data: `{selected}`")
    if active_df.empty and len(active_df.columns) == 0:
        st.warning(
            f"Worksheet '{selected}' is completely empty (no headers or rows). "
            "Select another worksheet or upload a workbook with column headers."
        )
    elif active_df.empty:
        st.warning(
            f"Worksheet '{selected}' has column headers ({', '.join(active_df.columns)}) but contains 0 records. "
            "You can add records via Manual Data Entry or Bulk CSV Import."
        )
    else:
        st.caption(f"Showing {len(active_df)} record(s) across {len(active_df.columns)} column(s).")
        st.dataframe(active_df, use_container_width=True, height=400)


def page_manual_entry() -> None:
    """Manual Data Entry form page."""
    st.header("Manual Data Entry")
    wb, sheet_name, df = _get_active_sheet_df()
    if wb is None or sheet_name is None or df is None:
        st.warning("Please upload an Excel workbook or load the sample file first.")
        render_load_sample_or_upload_prompt()
        return

    columns = list(df.columns) if len(df.columns) > 0 else list(STANDARD_COLUMNS)
    if len(df.columns) == 0:
        st.info(
            f"Worksheet '{sheet_name}' has no headers yet. Submitting this form will initialize standard employee columns."
        )

    schema = _detect_special_columns(columns)
    st.caption(f"Target Workbook: **{wb.filename}** | Worksheet: **{sheet_name}** | Current Records: **{len(df)}**")

    with st.form("manual_entry_form", clear_on_submit=False):
        st.subheader("Enter New Record")
        form_values: dict[str, Any] = {}
        custom_dept_value = ""

        left_col, right_col = st.columns(2)
        for idx, col_name in enumerate(columns):
            container = left_col if idx % 2 == 0 else right_col
            with container:
                lower_col = col_name.lower()
                is_req = col_name in schema["required_cols"]
                label = f"{col_name} *" if is_req else col_name

                if "date" in lower_col:
                    picked_date = st.date_input(
                        label,
                        value=date.today(),
                        key=f"form_input_{col_name}",
                    )
                    form_values[col_name] = picked_date.strftime("%Y-%m-%d")
                elif lower_col == "department":
                    dept_options = DEFAULT_DEPARTMENTS + ["Other (Specify)"]
                    chosen_dept = st.selectbox(label, options=dept_options, key=f"form_input_{col_name}")
                    if chosen_dept == "Other (Specify)":
                        custom_dept_value = st.text_input(
                            "Custom Department Name *",
                            placeholder="e.g., Legal & Compliance",
                            key="form_input_custom_dept",
                        )
                        form_values[col_name] = custom_dept_value
                    else:
                        form_values[col_name] = chosen_dept
                elif "email" in lower_col:
                    form_values[col_name] = st.text_input(
                        label,
                        placeholder="e.g., maya.patel@northstar-ops.example",
                        key=f"form_input_{col_name}",
                    )
                elif "phone" in lower_col:
                    form_values[col_name] = st.text_input(
                        label,
                        placeholder="e.g., +1-555-0192",
                        key=f"form_input_{col_name}",
                    )
                elif "name" in lower_col:
                    form_values[col_name] = st.text_input(
                        label,
                        placeholder="e.g., Maya Patel",
                        key=f"form_input_{col_name}",
                    )
                elif "position" in lower_col or "title" in lower_col or "role" in lower_col:
                    form_values[col_name] = st.text_input(
                        label,
                        placeholder="e.g., Data Operations Specialist",
                        key=f"form_input_{col_name}",
                    )
                else:
                    form_values[col_name] = st.text_input(label, key=f"form_input_{col_name}")

        submitted = st.form_submit_button("Validate & Add Record", type="primary")

    if submitted:
        target_df = df if len(df.columns) > 0 else pd.DataFrame(columns=columns)
        result = insert_single_record(
            existing_df=target_df,
            record=form_values,
            email_col=schema["email_col"],
            required_cols=schema["required_cols"],
            phone_col=schema["phone_col"],
            date_cols=schema["date_cols"],
        )

        summary = _get_activity_summary(sheet_name, target_df)
        if result.success:
            wb.sheets[sheet_name] = result.updated_df
            summary.added_records += 1
            _record_activity_event(
                action="Manual Entry",
                worksheet=sheet_name,
                details=f"Added '{form_values.get('Full Name', form_values.get(columns[0], 'Record'))}'",
                added=1,
                duplicates=0,
                invalid=0,
            )
            st.success(result.message)
        else:
            if result.validation.status == "duplicate":
                summary.duplicate_records += 1
            else:
                summary.invalid_records += 1
            _record_activity_event(
                action="Manual Entry Rejected",
                worksheet=sheet_name,
                details=result.message,
                added=0,
                duplicates=1 if result.validation.status == "duplicate" else 0,
                invalid=0 if result.validation.status == "duplicate" else 1,
            )
            st.error(f"Validation Failed: {result.message}")
            for issue in result.validation.issues:
                st.warning(f"• {issue.field}: {issue.message}")

    st.divider()
    st.subheader(f"Updated Worksheet Preview (`{sheet_name}`)")
    latest_df = wb.sheets[sheet_name]
    if latest_df.empty:
        st.info("No records in this worksheet yet.")
    else:
        st.dataframe(latest_df.tail(10), use_container_width=True)


def page_bulk_import() -> None:
    """Bulk CSV upload, column mapping, validation review, and import page."""
    st.header("Bulk CSV Import")
    wb, sheet_name, df = _get_active_sheet_df()
    if wb is None or sheet_name is None or df is None:
        st.warning("Please upload an Excel workbook or load the sample file first.")
        render_load_sample_or_upload_prompt()
        return

    if len(df.columns) == 0:
        st.error(
            f"Worksheet '{sheet_name}' has no column headers. Please select a worksheet with headers or upload a structured Excel file."
        )
        return

    col_up, col_sample = st.columns([2.2, 1.0])
    with col_up:
        csv_file = st.file_uploader(
            "Upload CSV file for bulk import (.csv)",
            type=["csv"],
            key="bulk_csv_uploader",
        )
    with col_sample:
        st.write("")
        st.write("")
        if SAMPLE_CSV_PATH.exists() and st.button(
            "Load Sample CSV (employees.csv)", type="secondary", use_container_width=True
        ):
            try:
                loaded_csv = load_csv_file(SAMPLE_CSV_PATH)
                st.session_state.bulk_csv_df = loaded_csv
                st.session_state.bulk_csv_name = SAMPLE_CSV_PATH.name
                st.session_state.csv_upload_signature = f"sample:{SAMPLE_CSV_PATH.name}"
                st.session_state.bulk_preview_result = None
                st.session_state.bulk_mapped_df = None
            except ExcelLoadError as exc:
                st.error(str(exc))

    if csv_file is not None:
        sig = f"{csv_file.name}:{csv_file.size}"
        if st.session_state.csv_upload_signature != sig:
            try:
                loaded_csv = load_csv_file(csv_file, filename=csv_file.name)
                st.session_state.bulk_csv_df = loaded_csv
                st.session_state.bulk_csv_name = csv_file.name
                st.session_state.csv_upload_signature = sig
                st.session_state.bulk_preview_result = None
                st.session_state.bulk_mapped_df = None
            except ExcelLoadError as exc:
                st.error(f"CSV Load Error: {exc}")

    csv_df: pd.DataFrame | None = st.session_state.bulk_csv_df
    if csv_df is None:
        st.info("Upload a `.csv` file or click **Load Sample CSV** to test bulk validation and import.")
        return

    st.success(
        f"Loaded CSV `{st.session_state.bulk_csv_name}` — {len(csv_df)} row(s), {len(csv_df.columns)} column(s)."
    )
    with st.expander("Preview Raw CSV Data", expanded=False):
        st.dataframe(csv_df, use_container_width=True)

    st.subheader("1. Map CSV Columns to Excel Columns")
    target_columns = list(df.columns)
    schema = _detect_special_columns(target_columns)
    csv_options = ["(Ignore / Leave Blank)"] + list(csv_df.columns)

    mapping: dict[str, str | None] = {}
    map_cols = st.columns(2)
    for idx, target_col in enumerate(target_columns):
        guessed = _guess_csv_column(target_col, list(csv_df.columns))
        default_index = csv_options.index(guessed) if guessed in csv_options else 0
        is_req = target_col in schema["required_cols"]
        label = f"{target_col} *" if is_req else target_col
        with map_cols[idx % 2]:
            selected_src = st.selectbox(
                label,
                options=csv_options,
                index=default_index,
                key=f"csv_map_{sheet_name}_{target_col}",
            )
            mapping[target_col] = None if selected_src == "(Ignore / Leave Blank)" else selected_src

    if st.button("Validate & Review Records", type="primary"):
        try:
            mapped_df = map_csv_columns(
                csv_df=csv_df,
                column_mapping=mapping,
                target_columns=target_columns,
                required_target_cols=schema["required_cols"],
            )
            preview_res = import_bulk_records(
                existing_df=df,
                mapped_df=mapped_df,
                email_col=schema["email_col"],
                required_cols=schema["required_cols"],
                phone_col=schema["phone_col"],
                date_cols=schema["date_cols"],
                commit_valid=False,
            )
            st.session_state.bulk_mapped_df = mapped_df
            st.session_state.bulk_preview_result = preview_res
        except ColumnMappingError as exc:
            st.session_state.bulk_preview_result = None
            st.error(f"Column Mapping Error: {exc}")

    preview_res = st.session_state.bulk_preview_result
    if preview_res is not None:
        report = preview_res.report
        st.divider()
        st.subheader("2. Validation Review Before Import")

        c1, c2, c3, c4 = st.columns(4)
        c1.metric("CSV Rows Checked", report.total_checked)
        c2.metric("Valid (Ready to Import)", report.valid_count)
        c3.metric("Duplicates Detected", report.duplicate_count)
        c4.metric("Invalid Records", report.invalid_count)

        tab_valid, tab_dup, tab_inv = st.tabs(
            [
                f"Valid Records ({report.valid_count})",
                f"Duplicates ({report.duplicate_count})",
                f"Invalid Records ({report.invalid_count})",
            ]
        )
        with tab_valid:
            if report.valid_df.empty:
                st.info("No valid non-duplicate records found in this CSV.")
            else:
                st.dataframe(report.valid_df, use_container_width=True)
        with tab_dup:
            if report.duplicate_df.empty:
                st.success("No duplicate records detected.")
            else:
                st.dataframe(report.duplicate_df, use_container_width=True)
        with tab_inv:
            if report.invalid_df.empty:
                st.success("No invalid records detected.")
            else:
                st.dataframe(report.invalid_df, use_container_width=True)

        st.write("")
        if report.valid_count > 0:
            if st.button(
                f"Confirm & Import {report.valid_count} Valid Record(s) into '{sheet_name}'",
                type="primary",
            ):
                final_res = import_bulk_records(
                    existing_df=df,
                    mapped_df=st.session_state.bulk_mapped_df,
                    email_col=schema["email_col"],
                    required_cols=schema["required_cols"],
                    phone_col=schema["phone_col"],
                    date_cols=schema["date_cols"],
                    commit_valid=True,
                )
                wb.sheets[sheet_name] = final_res.updated_df
                summary = _get_activity_summary(sheet_name, df)
                summary.added_records += final_res.added_count
                summary.duplicate_records += final_res.duplicate_count
                summary.invalid_records += final_res.invalid_count
                _record_activity_event(
                    action="Bulk CSV Import",
                    worksheet=sheet_name,
                    details=f"Imported {final_res.added_count} valid row(s) from '{st.session_state.bulk_csv_name}'",
                    added=final_res.added_count,
                    duplicates=final_res.duplicate_count,
                    invalid=final_res.invalid_count,
                )
                st.session_state.bulk_preview_result = None
                st.session_state.bulk_mapped_df = None
                st.success(
                    f"Imported {final_res.added_count} record(s) into '{sheet_name}'. "
                    f"Skipped {final_res.duplicate_count} duplicate(s) and {final_res.invalid_count} invalid row(s)."
                )
                st.rerun()
        else:
            st.warning("Import disabled because there are 0 valid records ready to insert.")


def page_data_validation() -> None:
    """Data Validation audit page for the currently selected worksheet."""
    st.header("Data Validation Audit")
    wb, sheet_name, df = _get_active_sheet_df()
    if wb is None or sheet_name is None or df is None:
        st.warning("Please upload an Excel workbook or load the sample file first.")
        render_load_sample_or_upload_prompt()
        return

    if df.empty:
        st.info(f"Worksheet '{sheet_name}' has no data rows to validate.")
        return

    columns = list(df.columns)
    defaults = _detect_special_columns(columns)

    with st.expander("Validation Rule Configuration", expanded=False):
        req_cols = st.multiselect(
            "Required Columns",
            options=columns,
            default=defaults["required_cols"],
            key=f"val_req_{sheet_name}",
        )
        email_options = ["(None)"] + columns
        default_email_idx = (
            email_options.index(defaults["email_col"])
            if defaults["email_col"] in email_options
            else 0
        )
        chosen_email = st.selectbox(
            "Email Column (for format & duplicate checks)",
            options=email_options,
            index=default_email_idx,
            key=f"val_email_{sheet_name}",
        )
        phone_options = ["(None)"] + columns
        default_phone_idx = (
            phone_options.index(defaults["phone_col"])
            if defaults["phone_col"] in phone_options
            else 0
        )
        chosen_phone = st.selectbox(
            "Phone Column (optional format check)",
            options=phone_options,
            index=default_phone_idx,
            key=f"val_phone_{sheet_name}",
        )
        date_cols = st.multiselect(
            "Date Columns",
            options=columns,
            default=defaults["date_cols"],
            key=f"val_dates_{sheet_name}",
        )

    report = validate_existing_dataframe(
        df=df,
        email_col=None if chosen_email == "(None)" else chosen_email,
        required_cols=req_cols,
        phone_col=None if chosen_phone == "(None)" else chosen_phone,
        date_cols=date_cols,
    )

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Rows Audited", report.total_checked)
    c2.metric("Clean Records", report.valid_count)
    c3.metric("Duplicate Records", report.duplicate_count)
    c4.metric("Invalid Records", report.invalid_count)

    if not report.has_errors:
        st.success(f"All {report.total_checked} record(s) in '{sheet_name}' passed validation cleanly.")
    else:
        st.warning(
            f"Found {report.duplicate_count} duplicate(s) and {report.invalid_count} invalid record(s) in '{sheet_name}'."
        )

    tab_issues, tab_dups, tab_inv, tab_clean = st.tabs(
        [
            f"All Issues ({len(report.issues)})",
            f"Duplicates ({report.duplicate_count})",
            f"Invalid Rows ({report.invalid_count})",
            f"Clean Rows ({report.valid_count})",
        ]
    )
    with tab_issues:
        if not report.issues:
            st.success("No validation issues found.")
        else:
            issues_df = pd.DataFrame(
                [
                    {
                        "Row #": issue.row_number,
                        "Field": issue.field,
                        "Issue Type": issue.issue_type,
                        "Message": issue.message,
                        "Identifier": issue.identifier,
                    }
                    for issue in report.issues
                ]
            )
            st.dataframe(issues_df, use_container_width=True, hide_index=True)
    with tab_dups:
        if report.duplicate_df.empty:
            st.success("No duplicates found inside the worksheet.")
        else:
            st.dataframe(report.duplicate_df, use_container_width=True, hide_index=True)
    with tab_inv:
        if report.invalid_df.empty:
            st.success("No invalid rows found inside the worksheet.")
        else:
            st.dataframe(report.invalid_df, use_container_width=True, hide_index=True)
    with tab_clean:
        st.dataframe(report.valid_df, use_container_width=True)


def page_export() -> None:
    """Export updated Excel workbook page."""
    st.header("Export Updated Workbook")
    wb, sheet_name, df = _get_active_sheet_df()
    if wb is None or sheet_name is None or df is None:
        st.warning("Please upload an Excel workbook or load the sample file first.")
        render_load_sample_or_upload_prompt()
        return

    summary = _get_activity_summary(sheet_name, df)
    st.subheader(f"Export Summary — Active Worksheet: `{sheet_name}`")
    render_kpi_cards(summary, len(df))
    st.write("")

    st.markdown(
        """
        <div class="section-card">
            <strong>Applied Professional Formatting</strong>
            <ul>
                <li>Bold white column headers with dark green background (<code>#1B7A43</code>)</li>
                <li>Auto-fitted column widths across all worksheets</li>
                <li>Standardized Excel date formatting (<code>yyyy-mm-dd</code>)</li>
                <li>Header row AutoFilter and frozen top header row</li>
                <li>Subtle alternating row shading and clean borders</li>
                <li>Safe export naming so your original file is never overwritten</li>
            </ul>
        </div>
        """,
        unsafe_allow_html=True,
    )

    schema = _detect_special_columns(list(df.columns))
    date_cols = set(schema["date_cols"])
    default_export_name = f"{Path(wb.filename).stem}_updated_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

    try:
        excel_bytes = export_workbook_to_bytes(wb.sheets, date_columns=date_cols)
    except ExcelExportError as exc:
        st.error(f"Export Error: {exc}")
        return

    col_dl, col_save = st.columns(2)
    with col_dl:
        st.download_button(
            label="Download Formatted Excel Workbook (.xlsx)",
            data=excel_bytes,
            file_name=default_export_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )

    with col_save:
        if st.button("Save New Copy to Local exports/ Folder", type="secondary", use_container_width=True):
            try:
                safe_path = build_safe_export_path(wb.filename, output_dir=EXPORTS_DIR)
                saved_path = export_workbook_to_file(
                    wb.sheets, output_path=safe_path, date_columns=date_cols
                )
                _record_activity_event(
                    action="Workbook Exported",
                    worksheet=sheet_name,
                    details=f"Saved formatted workbook to '{saved_path.name}'",
                    added=0,
                    duplicates=0,
                    invalid=0,
                )
                st.success(f"Saved safely to `{saved_path}` (original file untouched).")
            except (ExcelExportError, OSError) as exc:
                st.error(f"Could not save export file: {exc}")

    st.divider()
    st.subheader(f"Final Preview (`{sheet_name}` — {len(df)} total rows)")
    st.dataframe(df, use_container_width=True, height=340)


def main() -> None:
    """Application entrypoint."""
    inject_custom_css()
    init_session_state()
    selected_page = render_sidebar()

    if selected_page == "Dashboard Overview":
        page_dashboard()
    elif selected_page == "Upload Excel File":
        page_upload_excel()
    elif selected_page == "Manual Data Entry":
        page_manual_entry()
    elif selected_page == "Bulk CSV Import":
        page_bulk_import()
    elif selected_page == "Data Validation":
        page_data_validation()
    elif selected_page == "Export Workbook":
        page_export()


if __name__ == "__main__":
    main()
