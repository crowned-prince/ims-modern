from __future__ import annotations
import json
import hashlib
import os
from datetime import datetime
from pathlib import Path
from tempfile import TemporaryDirectory
import streamlit as st
import pandas as pd
from sqlalchemy.exc import SQLAlchemyError

from databridge.ai import DEFAULT_OLLAMA_URL, ask_data, list_ollama_models
from databridge.database import list_tables, make_engine, read_table, test_connection, write_table
from databridge.io import dataframe_to_csv_bytes, dataframe_to_excel_bytes, read_upload
from databridge.naming import safe_identifier, unique_name
from databridge.transform import clean_dataframe, combine_dataframes, convert_column, profile_dataframe
from databridge.ims_modern import (
    TABLE_PROFILES, append_to_ims_workbook_copy, append_to_sql_table,
    can_import_table, create_ims_workbook_snapshot_copy, create_sqlite_copy,
    identify_ims_table, inspect_sql_columns, match_columns, prepare_master_import,
    read_ims_workbook_tables, validate_ims_import,
)
from databridge.hosted_snapshot import load_hosted_snapshot
from databridge.ims_diagnostics import (
    MAX_PREVIEW_ROWS, PROTECTED_SNAPSHOT_ENTITIES, SQLITE_TABLE_BY_ENTITY,
    compare_ims_workbook_sqlite, inspect_ims_sqlite, safe_workspace_frames,
    validate_ims_sqlite,
)

APP_NAME = "IMS DataBridge"
APP_VERSION = "1.2.0-unified"
HOSTED_MODE = os.environ.get("IMSDATABRIDGE_HOSTED", "0") == "1"
st.set_page_config(page_title=APP_NAME, page_icon="🔄", layout="wide", initial_sidebar_state="expanded")
st.markdown(
    """<style>
    .stApp {background: linear-gradient(180deg, rgba(23,34,56,.035), transparent 240px);}
    .block-container {padding-top: 1.5rem; padding-bottom: 3rem; max-width: 1500px;}
    [data-testid='stMetric'] {background: var(--secondary-background-color); border: 1px solid rgba(128,128,128,.18); padding: 14px 16px; border-radius: 14px;}
    .db-hero {padding: 22px 24px; border-radius: 18px; background: linear-gradient(115deg,#142d4b,#245a72); color: white; margin-bottom: 18px;}
    .db-hero p {color: #dbeafe; margin-bottom: 0;}
    .db-chip {display:inline-block; padding:4px 10px; border-radius:99px; background:rgba(255,255,255,.14); margin-right:6px; font-size:12px;}
    div[data-testid='stTabs'] button {font-weight: 600;}
    </style>""", unsafe_allow_html=True
)

def _bootstrap_hosted_workspace() -> None:
    """Load the ticketed, sanitized and read-only IMS Modern snapshot."""
    if not HOSTED_MODE or st.session_state.get("hosted_snapshot_loaded"):
        return
    snapshot_raw = os.environ.get("IMSDATABRIDGE_SNAPSHOT", "")
    session_root = Path(os.environ.get("LOCALAPPDATA", Path.home())) / "IMS Modern" / "DataBridge" / "Sessions"
    try:
        datasets, info = load_hosted_snapshot(
            snapshot_raw,
            session_root,
            os.environ.get("IMSDATABRIDGE_TICKET", ""),
            str(st.query_params.get("ticket", "")),
        )
        st.session_state.datasets = datasets
        st.session_state.hosted_snapshot_loaded = True
        info["sessionId"] = os.environ.get("IMSDATABRIDGE_SESSION_ID", "")
        st.session_state.hosted_snapshot_info = info
        st.session_state.activity = [{
            "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "event": f"Opened read-only IMS Modern snapshot ({info['tables']} tables, {info['rows']:,} rows)",
        }]
    except Exception as exc:
        st.error(f"The IMS Modern snapshot could not be loaded safely: {exc}")
        st.stop()

if "datasets" not in st.session_state:
    st.session_state.datasets = {}
_bootstrap_hosted_workspace()
if "activity" not in st.session_state:
    st.session_state.activity = []
if "ai_history" not in st.session_state:
    st.session_state.ai_history = []


def log_event(message: str) -> None:
    st.session_state.activity.insert(0, {"time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "event": message})
    st.session_state.activity = st.session_state.activity[:100]


def add_dataset(name: str, frame: pd.DataFrame) -> str:
    clean_base = name.strip() or "dataset"
    final_name = unique_name(clean_base, set(st.session_state.datasets))
    st.session_state.datasets[final_name] = frame.copy()
    return final_name


def dataset_options() -> list[str]:
    return list(st.session_state.datasets.keys())


def show_profile(frame: pd.DataFrame) -> None:
    profile = profile_dataframe(frame)
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Rows", f"{profile['rows']:,}")
    c2.metric("Columns", f"{profile['columns']:,}")
    c3.metric("Duplicate rows", f"{profile['duplicate_rows']:,}")
    c4.metric("Memory", f"{profile['memory_mb']} MB")
    st.dataframe(pd.DataFrame(profile["column_profile"]), use_container_width=True, hide_index=True)


def render_home() -> None:
    st.markdown(
        f"""<div class='db-hero'><div><span class='db-chip'>LOCAL WORKSPACE</span><span class='db-chip'>VERSION {APP_VERSION}</span></div>
        <h1 style='margin:10px 0 4px;'>IMS DataBridge</h1>
        <p>Bring messy business data together. Clean it, combine it, move it, and ask questions about it.</p></div>""",
        unsafe_allow_html=True,
    )
    names = dataset_options()
    rows = sum(len(x) for x in st.session_state.datasets.values())
    a, b, c = st.columns(3)
    a.metric("Datasets in workspace", len(names))
    b.metric("Total loaded rows", f"{rows:,}")
    c.metric("Recent operations", len(st.session_state.activity))
    st.subheader("What this version can do")
    grid = st.columns(3)
    features = [
        ("01 · Import & inspect", "Load CSV, TXT, Excel workbooks, JSON, Parquet, or database tables. Preview data and profile columns."),
        ("02 · Clean & combine", "Trim text, normalize column names, remove duplicates, convert types, append rows, or join datasets."),
        ("03 · Move data", "Export to Excel/CSV or write tables to SQLite, PostgreSQL, MySQL/MariaDB, and SQL Server with the correct driver."),
        ("04 · AI analyst", "Ask business questions in plain English. A local Ollama model writes a read-only query against selected data."),
        ("05 · Review first", "See previews, conversion issues, schema details, and a local activity history before moving data."),
        ("06 · IMS Modern integration", "Compare the actual Excel + SQLite stores, check relationships, map fields, and create verified workbook snapshots."),
    ]
    for idx, (title, description) in enumerate(features):
        with grid[idx % 3]:
            with st.container(border=True):
                st.markdown(f"**{title}**")
                st.write(description)
    if HOSTED_MODE:
        info = st.session_state.get("hosted_snapshot_info", {})
        st.success(f"Connected to IMS Modern · read-only snapshot · {info.get('tables', 0)} tables · {info.get('rows', 0):,} rows. Changes in DataBridge are workspace-only until you explicitly export a reviewed copy.")
    else:
        st.info("Start in **Import & Inspect**. Load a file or connect to a database, then use the other sections to transform, export, or analyze it.")
    st.subheader("Workspace activity")
    if st.session_state.activity:
        st.dataframe(pd.DataFrame(st.session_state.activity), use_container_width=True, hide_index=True)
    else:
        st.caption("No operations yet.")


def render_import() -> None:
    st.title("Import & inspect")
    st.write("Load one or more files. Every worksheet in an Excel workbook becomes its own dataset.")
    uploads = st.file_uploader("Choose source files", type=["csv", "txt", "xlsx", "xlsm", "xls", "json", "parquet"], accept_multiple_files=True, key="file_uploader")
    if st.button("Import selected files", type="primary", disabled=not uploads):
        added, errors = [], []
        for upload in uploads or []:
            try:
                frames = read_upload(upload, upload.name)
                for sheet, frame in frames.items():
                    final = add_dataset(f"{Path(upload.name).stem}_{sheet}" if len(frames) > 1 else Path(upload.name).stem, frame)
                    added.append((final, frame.shape))
                    log_event(f"Imported {upload.name} → {final} ({len(frame):,} rows)")
            except Exception as exc:
                errors.append(f"{upload.name}: {exc}")
        for name, shape in added:
            st.success(f"Imported **{name}** — {shape[0]:,} rows × {shape[1]:,} columns.")
        for error in errors:
            st.error(error)
    names = dataset_options()
    if names:
        st.divider()
        chosen = st.selectbox("Inspect a loaded dataset", names, key="inspect_dataset")
        frame = st.session_state.datasets[chosen]
        left, right = st.columns([1.5, 1])
        with left:
            st.subheader("Data preview")
            st.dataframe(frame.head(100), use_container_width=True, height=360)
        with right:
            st.subheader("Dataset profile")
            show_profile(frame)
        with st.expander("Column names and data types"):
            st.json({str(col): str(frame[col].dtype) for col in frame.columns})
        if st.button("Remove this dataset from workspace", type="secondary"):
            del st.session_state.datasets[chosen]
            log_event(f"Removed workspace dataset {chosen}")
            st.rerun()


def render_studio() -> None:
    st.title("Data preparation studio")
    names = dataset_options()
    if not names:
        st.warning("Import a file or a database table first.")
        return
    st.subheader("Clean and transform")
    selected = st.selectbox("Dataset to prepare", names, key="studio_dataset")
    frame = st.session_state.datasets[selected]
    with st.container(border=True):
        trim = st.checkbox("Trim leading/trailing spaces in text cells", value=True)
        dedupe = st.checkbox("Remove exact duplicate rows", value=False)
        normalize = st.checkbox("Normalize column names to unique snake_case", value=False)
        fill = st.text_input("Fill missing values with this text (leave blank to skip)", value="")
        if st.button("Preview cleaning", type="primary"):
            cleaned, report = clean_dataframe(frame, trim_text=trim, drop_duplicates=dedupe, normalize_names=normalize, fill_missing=fill if fill != "" else None)
            st.session_state.pending_clean = (selected, cleaned, report)
    if st.session_state.get("pending_clean") and st.session_state.pending_clean[0] == selected:
        _, cleaned, report = st.session_state.pending_clean
        st.write("**Cleaning report**", report)
        st.dataframe(cleaned.head(50), use_container_width=True)
        save_col, overwrite_col = st.columns(2)
        with save_col:
            new_name = st.text_input("Save prepared data as", value=f"{selected}_clean", key="clean_name")
            if st.button("Save as new dataset"):
                final = add_dataset(new_name, cleaned)
                log_event(f"Created cleaned dataset {final}")
                st.success(f"Saved as {final}")
                st.session_state.pending_clean = None
        with overwrite_col:
            st.write("Replace the current in-memory copy")
            if st.button("Replace current dataset", type="secondary"):
                st.session_state.datasets[selected] = cleaned
                log_event(f"Replaced workspace dataset {selected} with cleaned data")
                st.session_state.pending_clean = None
                st.success("Workspace copy updated. Original source file/database has not been changed.")
                st.rerun()

    with st.expander("Convert a column type"):
        col = st.selectbox("Column", [str(x) for x in frame.columns], key="convert_col")
        target = st.selectbox("Convert to", ["Text", "Integer", "Decimal", "Date", "Boolean"], key="convert_type")
        if st.button("Preview type conversion"):
            try:
                converted, failures = convert_column(frame, col, target)
                st.session_state.pending_conversion = (selected, col, target, converted, failures)
            except Exception as exc:
                st.error(str(exc))
        pending_conversion = st.session_state.get("pending_conversion")
        if pending_conversion and pending_conversion[0] == selected:
            _, pending_col, pending_type, converted, failures = pending_conversion
            st.write(f"Values that became missing because they could not be converted: **{failures:,}**")
            st.dataframe(converted[[pending_col]].head(50), use_container_width=True)
            if st.button("Apply conversion to workspace copy", key="apply_convert"):
                st.session_state.datasets[selected] = converted
                log_event(f"Converted {selected}.{pending_col} to {pending_type}")
                st.session_state.pending_conversion = None
                st.success("Updated the in-memory dataset. Source database/file was not modified.")
                st.rerun()

    st.divider()
    st.subheader("Combine two datasets")
    if len(names) < 2:
        st.caption("Load at least two datasets to combine them.")
        return
    c1, c2 = st.columns(2)
    with c1:
        left_name = st.selectbox("First dataset", names, key="combine_left")
    with c2:
        right_name = st.selectbox("Second dataset", [x for x in names if x != left_name], key="combine_right")
    mode = st.radio("Combine method", ["Append rows", "Join columns"], horizontal=True)
    left = st.session_state.datasets[left_name]
    right = st.session_state.datasets[right_name]
    if mode == "Append rows":
        schema_mode = st.radio("Column matching", ["Union", "Intersection"], horizontal=True, help="Union keeps every column and leaves blanks where a dataset has no matching field. Intersection keeps only shared columns.")
        join_result = None
    else:
        match_a, match_b = st.columns(2)
        with match_a:
            left_on = st.selectbox("Matching field in first dataset", list(left.columns), key="left_join_key")
        with match_b:
            right_on = st.selectbox("Matching field in second dataset", list(right.columns), key="right_join_key")
        how = st.selectbox("Join type", ["left", "inner", "right", "outer"], index=0)
        schema_mode = "Union"
    output_name = st.text_input("Combined dataset name", value=f"{left_name}_plus_{right_name}")
    if st.button("Preview combination", type="primary"):
        try:
            if mode == "Append rows":
                combined = combine_dataframes(left, right, mode, schema_mode=schema_mode)
            else:
                combined = combine_dataframes(left, right, mode, left_on=left_on, right_on=right_on, how=how)
            st.session_state.pending_combine = (left_name, right_name, mode, output_name, combined)
        except Exception as exc:
            st.error(f"Could not combine datasets: {exc}")
    pending = st.session_state.get("pending_combine")
    if pending and pending[:3] == (left_name, right_name, mode):
        _, _, _, pending_name, combined = pending
        st.write(f"Preview: **{len(combined):,} rows × {len(combined.columns):,} columns**")
        st.dataframe(combined.head(100), use_container_width=True)
        if st.button("Save combined dataset"):
            final = add_dataset(pending_name, combined)
            log_event(f"Combined {left_name} and {right_name} into {final}")
            st.success(f"Saved {final}")
            st.session_state.pending_combine = None


def render_connect() -> None:
    st.title("Database connections & exports")
    st.caption("Use a SQLAlchemy URL. Drivers are included for SQLite, PostgreSQL, and MySQL; SQL Server needs its ODBC driver and pyodbc installed separately.")
    tab_import, tab_export = st.tabs(["Import from SQL", "Export to file or SQL"])
    with tab_import:
        st.subheader("Connect to a source database")
        source_url = st.text_input("Source database URL", placeholder="sqlite:///./ims_source.db  |  postgresql+psycopg://user:password@host:5432/database", type="password", key="source_url")
        if st.button("Test and load table list", type="primary"):
            try:
                engine = make_engine(source_url)
                test_connection(engine)
                tables = list_tables(engine)
                st.session_state.source_tables = tables
                st.session_state.source_url_session = source_url
                st.success(f"Connected. Found {len(tables)} tables.")
                engine.dispose()
            except Exception as exc:
                st.error(f"Connection failed: {exc}")
        if st.session_state.get("source_tables"):
            tables = st.session_state.source_tables
            labels = [f"{x['schema'] + '.' if x['schema'] else ''}{x['table']}" for x in tables]
            selected_label = st.selectbox("Table to import", labels)
            selected_item = tables[labels.index(selected_label)]
            import_name = st.text_input("Dataset name", value=str(selected_item["table"]))
            max_rows = st.number_input("Maximum rows to import", min_value=1_000, max_value=2_000_000, value=250_000, step=10_000)
            if st.button("Import table into workspace"):
                try:
                    engine = make_engine(st.session_state.source_url_session)
                    frame = read_table(engine, str(selected_item["table"]), selected_item["schema"], int(max_rows))
                    engine.dispose()
                    final = add_dataset(import_name, frame)
                    log_event(f"Imported SQL table {selected_label} into {final} ({len(frame):,} rows)")
                    st.success(f"Imported as {final}: {len(frame):,} rows.")
                except Exception as exc:
                    st.error(f"Import failed: {exc}")
    with tab_export:
        names = dataset_options()
        if not names:
            st.warning("Import or create a dataset before exporting.")
            return
        selected = st.selectbox("Dataset to export", names, key="export_dataset")
        frame = st.session_state.datasets[selected]
        st.write(f"Selected: **{len(frame):,} rows × {len(frame.columns):,} columns**")
        fmt = st.radio("Export format", ["Excel workbook (.xlsx)", "CSV (.csv)", "SQL database table"], horizontal=True)
        if fmt == "Excel workbook (.xlsx)":
            try:
                payload = dataframe_to_excel_bytes(frame, safe_identifier(selected)[:31])
                st.download_button("Download Excel workbook", payload, file_name=f"{safe_identifier(selected)}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            except Exception as exc:
                st.error(str(exc))
        elif fmt == "CSV (.csv)":
            st.download_button("Download CSV file", dataframe_to_csv_bytes(frame), file_name=f"{safe_identifier(selected)}.csv", mime="text/csv")
        else:
            target_url = st.text_input("Target database URL", placeholder="sqlite:///./ims_target.db  |  postgresql+psycopg://user:password@host:5432/database", type="password", key="target_url")
            table_name = st.text_input("Destination table name", value=safe_identifier(selected))
            exists_mode = st.selectbox("When the table already exists", ["fail", "append", "replace"], help="Fail is safest. Append adds rows. Replace drops and recreates the destination table.")
            confirm_replace = True
            if exists_mode == "replace":
                confirm_replace = st.checkbox("I understand that Replace overwrites the existing destination table.", value=False)
            ims_profile = identify_ims_table(table_name)
            if ims_profile:
                st.error(f"'{table_name}' matches a documented IMS Modern table. Use the guarded IMS Modern Integration page instead; the generic exporter is blocked from bypassing IMS validation and copy safeguards.")
            if st.button("Write dataset to SQL table", type="primary", disabled=(not target_url or not table_name or not confirm_replace or ims_profile is not None)):
                try:
                    engine = make_engine(target_url)
                    test_connection(engine)
                    count = write_table(frame, engine, table_name, if_exists=exists_mode)
                    engine.dispose()
                    log_event(f"Exported {count:,} rows from {selected} to SQL table {table_name} ({exists_mode})")
                    st.success(f"Export complete: {count:,} rows written to {table_name}.")
                except Exception as exc:
                    st.error(f"SQL export failed: {exc}")



def _render_mapping_editor(source: pd.DataFrame, target_columns: list[str], target_table: str, key_suffix: str) -> dict[str, str]:
    suggestions = match_columns(source.columns, target_columns, target_table)
    editor = st.data_editor(
        suggestions,
        key=f"ims_mapping_{key_suffix}",
        use_container_width=True,
        hide_index=True,
        disabled=["Source column", "Confidence", "Match reason"],
        column_config={
            "Target column": st.column_config.SelectboxColumn(
                "Target column", options=[""] + target_columns, required=False,
                help="Choose the IMS field for this source column. Each destination field can be used once.",
            ),
            "Confidence": st.column_config.NumberColumn("Confidence", format="%.0%%"),
        },
    )
    mapping: dict[str, str] = {}
    used_targets: set[str] = set()
    for _, row in editor.iterrows():
        source_name = str(row.get("Source column", ""))
        target_name = str(row.get("Target column", "")).strip()
        if source_name in source.columns and target_name in target_columns:
            if target_name in used_targets:
                st.error(f"Destination field '{target_name}' is selected more than once. Keep only one source mapping per target field.")
                continue
            mapping[source_name] = target_name
            used_targets.add(target_name)
    return mapping



def _render_ims_pair_diagnostics() -> None:
    st.subheader("Analyze your actual IMS Modern workbook + SQLite pair")
    st.write("Upload the workbook and database copies together. DataBridge compares their real schemas and records, checks business relationships, and can create a refreshed workbook copy from SQLite.")
    st.info("The SQLite file is inspected in read-only mode. The original workbook and database are never overwritten. Protected Users, Settings and AuditLog tables remain exactly as they are in the workbook; their SQLite values are not transferred or displayed.")
    left, right = st.columns(2)
    with left:
        workbook_upload = st.file_uploader("IMS Modern Excel copy (.xlsm / .xlsx)", type=["xlsm", "xlsx"], key="ims_pair_workbook_upload")
    with right:
        sqlite_upload = st.file_uploader("IMS Modern SQLite copy (.db / .sqlite)", type=["db", "sqlite", "sqlite3"], key="ims_pair_sqlite_upload")

    if workbook_upload is None or sqlite_upload is None:
        st.caption("Select both files to run the paired-store inspection. This project ZIP does not embed your business records.")
        return

    workbook_payload = workbook_upload.getvalue()
    sqlite_payload = sqlite_upload.getvalue()
    input_digest = hashlib.sha256(workbook_payload).hexdigest() + hashlib.sha256(sqlite_payload).hexdigest()
    if st.button("Analyze both IMS files", type="primary", key="ims_pair_analyze"):
        try:
            with st.spinner("Reading table definitions and checking database relationships…"):
                workbook_tables = read_ims_workbook_tables(workbook_payload, workbook_upload.name)
                with TemporaryDirectory(prefix="ims_pair_inspect_") as temp_dir:
                    db_path = Path(temp_dir) / (Path(sqlite_upload.name).name or "IMS-Local.db")
                    db_path.write_bytes(sqlite_payload)
                    sqlite_info = inspect_ims_sqlite(db_path)
                    validation = validate_ims_sqlite(db_path)
                st.session_state.ims_pair_workbook_tables = workbook_tables
                st.session_state.ims_pair_sqlite_info = sqlite_info
                st.session_state.ims_pair_validation = validation
                st.session_state.ims_pair_workbook_payload = workbook_payload
                st.session_state.ims_pair_workbook_filename = workbook_upload.name
                st.session_state.ims_pair_digest = input_digest
                st.session_state.pop("ims_pair_snapshot", None)
                st.session_state.pop("ims_pair_snapshot_name", None)
                st.success("Both files were inspected. No source file was changed.")
        except Exception as exc:
            st.error(f"IMS pair inspection failed: {exc}")

    if st.session_state.get("ims_pair_digest") != input_digest:
        st.caption("Run Analyze both IMS files to inspect the currently selected files.")
        return

    workbook_tables = st.session_state.ims_pair_workbook_tables
    sqlite_info = st.session_state.ims_pair_sqlite_info
    validation = st.session_state.ims_pair_validation
    comparison = compare_ims_workbook_sqlite(workbook_tables, sqlite_info)
    errors = int((validation["Severity"] == "ERROR").sum()) if not validation.empty else 0
    warnings = int((validation["Severity"] == "WARNING").sum()) if not validation.empty else 0
    excel_rows = sum(item.record_count for item in workbook_tables.values())
    sql_rows = sum(item["row_count"] for item in sqlite_info["tables"].values())
    a, b, c, d = st.columns(4)
    a.metric("Excel named tables", len(workbook_tables))
    b.metric("SQLite tables", len(sqlite_info["tables"]))
    c.metric("SQLite records", f"{sql_rows:,}")
    d.metric("Validation errors", errors)
    st.caption(f"Workbook table records: {excel_rows:,} · SQLite integrity_check: {'OK' if sqlite_info['integrity'] == ['ok'] else 'FAILED'} · Logical checks: {errors} error(s), {warnings} warning(s)")

    st.markdown("**Workbook ↔ SQLite schema comparison**")
    st.dataframe(comparison, use_container_width=True, hide_index=True)
    with st.expander("SQLite integrity and relationship checks", expanded=(errors > 0)):
        st.dataframe(validation, use_container_width=True, hide_index=True)
        if sqlite_info.get("declared_foreign_key_count", 0) == 0:
            st.warning("The inspected SQLite schema has no declared FOREIGN KEY constraints. DataBridge therefore checks the IMS relationships itself before exports/imports; keep backups and do not disable these checks.")

    safe_frames = safe_workspace_frames(sqlite_info)
    if safe_frames:
        st.markdown("**Load a safe business table into the workspace**")
        labels = [f"{SQLITE_TABLE_BY_ENTITY[entity]} · {len(frame):,} rows" for entity, frame in safe_frames.items()]
        selected_label = st.selectbox("SQLite table to load", labels, key="ims_pair_load_table")
        selected_entity = list(safe_frames.keys())[labels.index(selected_label)]
        if st.button("Load selected table", key="ims_pair_load_button"):
            dataset_name = add_dataset(f"IMS_{SQLITE_TABLE_BY_ENTITY[selected_entity]}", safe_frames[selected_entity])
            log_event(f"Loaded {len(safe_frames[selected_entity]):,} rows from IMS SQLite table {SQLITE_TABLE_BY_ENTITY[selected_entity]}")
            st.success(f"Loaded the safe business table as {dataset_name}.")

    st.divider()
    st.markdown("**Create a business-data workbook copy from SQLite**")
    st.warning("This is not a complete Excel-mode database clone. Selected business tables are replaced in a new workbook copy using SQLite rows. Users, Settings and AuditLog remain unchanged from the workbook, so keep IMS Modern using SQLite as the source of truth unless you separately plan and verify a full system-table migration.")
    exportable_tables = [p.table_name for p in TABLE_PROFILES if p.entity not in PROTECTED_SNAPSHOT_ENTITIES]
    selected_tables = st.multiselect(
        "Business tables to refresh in the new workbook copy",
        options=exportable_tables,
        default=exportable_tables,
        key="ims_pair_snapshot_tables",
        help="Selected ListObjects are replaced (not appended) in a separate .xlsm copy. Users, Settings and AuditLog remain unchanged in the workbook.",
    )
    over_limit = []
    for profile in TABLE_PROFILES:
        if profile.table_name in selected_tables:
            sql_name = SQLITE_TABLE_BY_ENTITY[profile.entity]
            if sqlite_info["tables"].get(sql_name, {}).get("row_count", 0) > MAX_PREVIEW_ROWS:
                over_limit.append(sql_name)
    if over_limit:
        st.error("The following selected tables exceed the current safe in-memory snapshot limit: " + ", ".join(over_limit) + ". Reduce the dataset or use a dedicated SQL export workflow.")
    confirm_snapshot = st.checkbox(
        "I understand selected workbook tables will be replaced with SQLite data in a new copy; this is not a full Excel-mode database migration and does not write back to SQLite.",
        key="ims_pair_snapshot_ack",
    )
    integrity_failed = sqlite_info.get("integrity") != ["ok"]
    validation_blocked = bool(errors or integrity_failed)
    if validation_blocked:
        st.error("Snapshot export is blocked until all ERROR-level validation findings are resolved and SQLite integrity_check passes. WARNING findings remain visible for review.")
    if st.button(
        "Build new business-data workbook copy",
        type="primary",
        disabled=(not selected_tables or not confirm_snapshot or bool(over_limit) or validation_blocked),
        key="ims_pair_snapshot_button",
    ):
        try:
            with st.spinner("Refreshing selected Excel tables in a separate workbook copy…"):
                result_bytes, result_name, result_report = create_ims_workbook_snapshot_copy(
                    st.session_state.ims_pair_workbook_payload,
                    st.session_state.ims_pair_workbook_filename,
                    sqlite_info["frames"],
                    workbook_tables,
                    selected_tables,
                )
            st.session_state.ims_pair_snapshot = result_bytes
            st.session_state.ims_pair_snapshot_name = result_name
            st.session_state.ims_pair_snapshot_report = result_report
            log_event(f"Created {result_name} from the inspected IMS SQLite copy")
            st.success("New business-data workbook copy created and structurally verified. The original workbook and database remain untouched. The output is not a full Excel-mode database clone.")
        except Exception as exc:
            st.error(f"Could not create the Excel snapshot: {exc}")
            st.caption("This operation requires Windows, desktop Microsoft Excel, and pywin32. The output is verified for table row counts, headers, and VBA-project presence before download.")
    if st.session_state.get("ims_pair_snapshot"):
        st.dataframe(st.session_state.get("ims_pair_snapshot_report"), use_container_width=True, hide_index=True)
        st.download_button(
            "Download refreshed IMS Modern workbook copy",
            data=st.session_state.ims_pair_snapshot,
            file_name=st.session_state.ims_pair_snapshot_name,
            mime="application/vnd.ms-excel.sheet.macroEnabled.12" if st.session_state.ims_pair_snapshot_name.lower().endswith(".xlsm") else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )


def render_ims_integration() -> None:
    st.title("IMS Modern integration")
    st.write("Inspect an IMS Modern workbook or database copy, recognize its schema, map incoming fields, validate the data, and create a separate updated copy.")
    st.warning("Use a backup/test copy first. DataBridge never overwrites the uploaded workbook. Direct imports are limited to master data; transactions, users, settings and audit history are protected.")
    pair_tab, excel_tab, sql_tab, profile_tab = st.tabs(["Paired files & diagnostics", "Excel workbook copy", "SQLite / SQL database", "IMS schema profile"])

    with pair_tab:
        _render_ims_pair_diagnostics()

    with excel_tab:
        st.subheader("Inspect an IMS Modern workbook")
        workbook_upload = st.file_uploader("Upload a copy of your IMS Modern workbook (.xlsm / .xlsx)", type=["xlsm", "xlsx"], key="ims_modern_workbook_upload")
        if workbook_upload is not None:
            try:
                payload = workbook_upload.getvalue()
                digest = hashlib.sha256(payload).hexdigest()
                if st.session_state.get("ims_workbook_hash") != digest:
                    table_objects = read_ims_workbook_tables(payload, workbook_upload.name)
                    st.session_state.ims_workbook_payload = payload
                    st.session_state.ims_workbook_filename = workbook_upload.name
                    st.session_state.ims_workbook_tables = table_objects
                    st.session_state.ims_workbook_hash = digest
                    st.session_state.pop("ims_updated_workbook", None)
                    st.session_state.pop("ims_updated_workbook_name", None)
                    st.session_state.pop("ims_updated_workbook_signature", None)
                st.success(f"Inspected {len(st.session_state.ims_workbook_tables)} named Excel table(s) from {workbook_upload.name}.")
            except Exception as exc:
                st.error(f"Workbook inspection failed: {exc}")

        table_objects = st.session_state.get("ims_workbook_tables", {})
        if not table_objects:
            st.info("Upload an IMS Modern workbook copy to discover its actual ListObject names, worksheet locations, column headers and existing rows.")
        else:
            inventory_rows = []
            for table_name, item in table_objects.items():
                profile = identify_ims_table(table_name)
                inventory_rows.append({
                    "Table": table_name,
                    "Worksheet": item.worksheet,
                    "Rows": item.record_count if item.record_count else len(item.frame),
                    "Columns": len(item.frame.columns),
                    "IMS area": profile.purpose if profile else "Unrecognized table",
                    "Import policy": "Master data only" if profile and profile.write_policy == "master" else ("Read/export only" if profile else "Inspect only"),
                })
            st.dataframe(pd.DataFrame(inventory_rows), use_container_width=True, hide_index=True)
            all_names = list(table_objects.keys())
            selected_table = st.selectbox("IMS table to inspect", all_names, key="ims_excel_inspect_table")
            selected_item = table_objects[selected_table]
            a, b, c = st.columns(3)
            a.metric("Rows", f"{selected_item.record_count if selected_item.record_count else len(selected_item.frame):,}")
            b.metric("Columns", len(selected_item.frame.columns))
            c.metric("Worksheet", selected_item.worksheet)
            selected_profile = identify_ims_table(selected_table)
            if selected_profile and selected_profile.write_policy == "blocked":
                st.warning("This is a protected system table. DataBridge hides its row values (including credentials and local settings) and exposes only its structure and record count.")
                st.dataframe(pd.DataFrame(columns=selected_item.frame.columns), use_container_width=True, height=120)
            else:
                st.dataframe(selected_item.frame.head(100), use_container_width=True, height=280)
                if st.button("Load this IMS table into the DataBridge workspace", key="load_ims_table"):
                    final = add_dataset(f"IMS_{selected_table}", selected_item.frame)
                    log_event(f"Loaded IMS workbook table {selected_table} into workspace as {final}")
                    st.success(f"Loaded {len(selected_item.frame):,} rows as {final}.")
            st.caption("Column headers come from the workbook you uploaded, not guessed names from a template.")

            st.divider()
            st.subheader("Map and validate incoming data")
            importable_tables = [name for name in all_names if can_import_table(name)]
            if not importable_tables:
                st.warning("This workbook copy does not contain a recognized, importable master-data table. You can still inspect and export its tables.")
            elif not dataset_options():
                st.info("Import a CSV, Excel, JSON or SQL dataset into the workspace first.")
            else:
                left, right = st.columns(2)
                with left:
                    target_table = st.selectbox("Destination IMS master-data table", importable_tables, key="ims_excel_import_table")
                with right:
                    source_name = st.selectbox("Incoming DataBridge dataset", dataset_options(), key="ims_excel_source_dataset")
                source_frame = st.session_state.datasets[source_name]
                target_frame = table_objects[target_table].frame
                st.write(f"Incoming: **{len(source_frame):,} rows × {len(source_frame.columns)} columns** · Existing target records: **{len(target_frame):,}**")
                mapping = _render_mapping_editor(source_frame, list(target_frame.columns), target_table, f"excel_{target_table}_{source_name}")
                prepared_source, prepared_mapping, id_meta = prepare_master_import(source_frame, target_table, mapping, existing=target_frame)
                if id_meta.get("generated", 0):
                    st.info(f"DataBridge will generate {id_meta['generated']:,} missing {id_meta['column']} value(s) using the IMS ID pattern {id_meta['prefix']}-00001, continuing after existing IDs.")
                    st.dataframe(prepared_source[[id_meta['source_column']]].head(20), use_container_width=True, hide_index=True)
                excel_reference_tables = {}
                for ref_name, ref_item in table_objects.items():
                    ref_profile = identify_ims_table(ref_name)
                    if ref_profile and ref_profile.entity in {"categories", "suppliers"}:
                        excel_reference_tables[ref_profile.entity] = ref_item.frame
                issues = validate_ims_import(prepared_source, target_table, prepared_mapping, existing=target_frame, reference_tables=excel_reference_tables)
                source_digest = hashlib.sha256(prepared_source.to_json(orient="split", date_format="iso", default_handler=str).encode("utf-8")).hexdigest()
                workflow_signature = hashlib.sha256(json.dumps([st.session_state.ims_workbook_hash, target_table, source_name, prepared_mapping, source_digest], sort_keys=True, default=str).encode("utf-8")).hexdigest()
                if st.session_state.get("ims_updated_workbook_signature") != workflow_signature:
                    st.session_state.pop("ims_updated_workbook", None)
                    st.session_state.pop("ims_updated_workbook_name", None)
                errors = int((issues["Severity"] == "ERROR").sum()) if not issues.empty else 0
                warnings = int((issues["Severity"] == "WARNING").sum()) if not issues.empty else 0
                m1, m2, m3 = st.columns(3)
                m1.metric("Mapped fields", len(prepared_mapping))
                m2.metric("Validation errors", errors)
                m3.metric("Warnings", warnings)
                st.dataframe(issues, use_container_width=True, hide_index=True, height=230)
                st.caption("A successful preflight checks recognizable required fields, numeric/date validity and duplicate keys against the records visible in this workbook table.")
                if can_import_table(target_table):
                    acknowledge = st.checkbox("I am using a disposable or backed-up workbook copy, and I understand a new output workbook will be created.", key=f"ims_excel_ack_{target_table}")
                    if st.button("Build updated IMS workbook copy", type="primary", disabled=(errors > 0 or not prepared_mapping or not acknowledge), key="ims_excel_append_button"):
                        try:
                            result_bytes, result_name = append_to_ims_workbook_copy(
                                st.session_state.ims_workbook_payload,
                                st.session_state.ims_workbook_filename,
                                target_table,
                                prepared_source,
                                prepared_mapping,
                            )
                            st.session_state.ims_updated_workbook = result_bytes
                            st.session_state.ims_updated_workbook_name = result_name
                            st.session_state.ims_updated_workbook_signature = workflow_signature
                            log_event(f"Prepared {len(source_frame):,} validated rows for {target_table} in a new workbook copy")
                            st.success("New workbook copy created. The uploaded source workbook was not changed.")
                        except Exception as exc:
                            st.error(f"Could not create the updated workbook: {exc}")
                            st.caption("Direct Excel ListObject import requires Windows with desktop Excel installed and pywin32 in the DataBridge virtual environment.")
                if st.session_state.get("ims_updated_workbook"):
                    st.download_button(
                        "Download updated IMS Modern workbook copy",
                        data=st.session_state.ims_updated_workbook,
                        file_name=st.session_state.ims_updated_workbook_name,
                        mime="application/vnd.ms-excel.sheet.macroEnabled.12" if st.session_state.ims_updated_workbook_name.lower().endswith(".xlsm") else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                    )

    with sql_tab:
        st.subheader("Connect to a copy of the IMS Modern SQL database")
        st.caption("SQLite databases are copied automatically before importing. For other SQL engines, connect only to a separate test/staging copy that you are authorized to update.")
        database_url = st.text_input("Database URL", type="password", placeholder="sqlite:///C:/IMS/IMS-Test.db", key="ims_sql_database_url")
        if st.button("Inspect SQL database schema", key="ims_sql_inspect_button", disabled=not database_url):
            try:
                engine = make_engine(database_url)
                test_connection(engine)
                tables = list_tables(engine)
                st.session_state.ims_sql_tables = tables
                st.session_state.ims_sql_url = database_url
                st.session_state.pop("ims_sql_output", None)
                st.success(f"Connected. Found {len(tables)} tables.")
                engine.dispose()
            except Exception as exc:
                st.error(f"Database inspection failed: {exc}")
        sql_tables = st.session_state.get("ims_sql_tables", [])
        if sql_tables and st.session_state.get("ims_sql_url"):
            labels = [f"{item['schema'] + '.' if item.get('schema') else ''}{item['table']}" for item in sql_tables]
            selected_label = st.selectbox("SQL destination table", labels, key="ims_sql_target_table")
            selected_item = sql_tables[labels.index(selected_label)]
            actual_table = str(selected_item["table"])
            profile = identify_ims_table(actual_table)
            if not profile:
                st.warning("This table name does not match a documented IMS Modern entity. It can be imported through the generic SQL connector, but the guarded IMS import workflow will not write to it.")
            elif not can_import_table(actual_table):
                st.error(f"Protected table: {profile.purpose}. {_write_policy_for_ui(profile.write_policy)}")
            elif not dataset_options():
                st.info("Import a dataset into the workspace before mapping SQL fields.")
            else:
                try:
                    engine = make_engine(st.session_state.ims_sql_url)
                    existing_sql = read_table(engine, actual_table, selected_item.get("schema"), row_limit=250_000)
                    sql_metadata = inspect_sql_columns(engine, actual_table, selected_item.get("schema"))
                    required_sql_columns = sql_metadata.loc[
                        (~sql_metadata["Nullable"]) & (~sql_metadata["Primary key"]) & (~sql_metadata["Generated"]) & (sql_metadata["Default"] == ""), "Column"
                    ].astype(str).tolist()
                    sql_reference_tables = {}
                    for ref_entity in ("categories", "suppliers"):
                        ref_matches = [item for item in sql_tables if identify_ims_table(str(item["table"])) and identify_ims_table(str(item["table"])).entity == ref_entity]
                        if len(ref_matches) == 1:
                            try:
                                sql_reference_tables[ref_entity] = read_table(engine, str(ref_matches[0]["table"]), ref_matches[0].get("schema"), row_limit=250_000)
                            except Exception:
                                pass
                    engine.dispose()
                    st.write(f"Target table: **{actual_table}** · inspected rows: **{len(existing_sql):,}**")
                    if len(existing_sql) >= 250_000:
                        st.warning("The duplicate preflight preview is capped at 250,000 rows. Review destination keys in the full database before importing larger tables.")
                    source_name = st.selectbox("Incoming DataBridge dataset", dataset_options(), key="ims_sql_source_dataset")
                    source_frame = st.session_state.datasets[source_name]
                    mapping = _render_mapping_editor(source_frame, list(existing_sql.columns), actual_table, f"sql_{selected_label}_{source_name}")
                    prepared_source, prepared_mapping, id_meta = prepare_master_import(source_frame, actual_table, mapping, existing=existing_sql)
                    if id_meta.get("generated", 0):
                        st.info(f"DataBridge will generate {id_meta['generated']:,} missing {id_meta['column']} value(s) using the IMS ID pattern {id_meta['prefix']}-00001, continuing after existing IDs.")
                        st.dataframe(prepared_source[[id_meta['source_column']]].head(20), use_container_width=True, hide_index=True)
                    issues = validate_ims_import(
                        prepared_source, actual_table, prepared_mapping, existing=existing_sql,
                        required_target_columns=required_sql_columns,
                        reference_tables=sql_reference_tables,
                    )
                    sql_source_digest = hashlib.sha256(prepared_source.to_json(orient="split", date_format="iso", default_handler=str).encode("utf-8")).hexdigest()
                    sql_workflow_signature = hashlib.sha256(json.dumps([st.session_state.ims_sql_url, selected_label, source_name, prepared_mapping, sql_source_digest], sort_keys=True, default=str).encode("utf-8")).hexdigest()
                    if st.session_state.get("ims_sql_output_signature") != sql_workflow_signature:
                        st.session_state.pop("ims_sql_output", None)
                    errors = int((issues["Severity"] == "ERROR").sum()) if not issues.empty else 0
                    warnings = int((issues["Severity"] == "WARNING").sum()) if not issues.empty else 0
                    x1, x2, x3 = st.columns(3)
                    x1.metric("Mapped fields", len(prepared_mapping))
                    x2.metric("Validation errors", errors)
                    x3.metric("Warnings", warnings)
                    st.dataframe(issues, use_container_width=True, hide_index=True, height=220)
                    is_sqlite = False
                    try:
                        probe = make_engine(st.session_state.ims_sql_url)
                        is_sqlite = probe.dialect.name == "sqlite"
                        probe.dispose()
                    except Exception:
                        pass
                    remote_ack = True if is_sqlite else st.checkbox("I confirm this is a separate SQL staging/test database, not a live production database.", key="ims_sql_remote_ack")
                    if st.button("Create safe SQL import copy", type="primary", disabled=(errors > 0 or not prepared_mapping or not remote_ack), key="ims_sql_import_button"):
                        try:
                            source_engine = make_engine(st.session_state.ims_sql_url)
                            if source_engine.dialect.name == "sqlite":
                                output_engine, output_name, output_path = create_sqlite_copy(source_engine)
                                source_engine.dispose()
                                try:
                                    count = append_to_sql_table(prepared_source, output_engine, actual_table, prepared_mapping, schema=selected_item.get("schema"))
                                    output_engine.dispose()
                                    output_bytes = Path(output_path).read_bytes()
                                    st.session_state.ims_sql_output = (output_bytes, output_name)
                                    st.session_state.ims_sql_output_signature = sql_workflow_signature
                                except Exception:
                                    output_engine.dispose()
                                    raise
                                log_event(f"Created SQLite copy {output_name} with {count:,} rows appended to {actual_table}")
                                st.success(f"Created a separate SQLite copy and appended {count:,} rows to {actual_table}.")
                            else:
                                try:
                                    count = append_to_sql_table(prepared_source, source_engine, actual_table, prepared_mapping, schema=selected_item.get("schema"))
                                finally:
                                    source_engine.dispose()
                                log_event(f"Appended {count:,} rows to SQL staging table {actual_table}")
                                st.success(f"Appended {count:,} rows to the confirmed staging database.")
                        except Exception as exc:
                            st.error(f"SQL import failed and the write transaction was rolled back where supported: {exc}")
                    if st.session_state.get("ims_sql_output"):
                        sql_bytes, sql_name = st.session_state.ims_sql_output
                        st.download_button("Download updated SQLite database copy", sql_bytes, file_name=sql_name, mime="application/vnd.sqlite3")
                except Exception as exc:
                    st.error(f"Could not inspect the selected SQL table: {exc}")

    with profile_tab:
        st.subheader("Documented IMS Modern table profile")
        profile_frame = pd.DataFrame([
            {
                "Excel table": p.table_name,
                "SQLite table": SQLITE_TABLE_BY_ENTITY[p.entity],
                "Worksheet": p.worksheet,
                "Purpose": p.purpose,
                "Import policy": "Master data import" if p.write_policy == "master" else ("Protected system data" if p.write_policy == "blocked" else "Transaction export only"),
            }
            for p in TABLE_PROFILES
        ])
        st.dataframe(profile_frame, use_container_width=True, hide_index=True)
        st.markdown("**Why transaction tables are protected:** direct row insertion can bypass invoice numbering, stock decrement/increase, movement records, aggregate totals, and the modern app's audit logic. Use IMS Modern to create sales, purchases, expenses and stock adjustments.")
        st.markdown("**Protected tables:** user accounts, roles, store settings, and audit history are never bulk-imported by this workflow.")
        st.markdown("**Schema matching:** actual table headers are discovered from the chosen copy. Matching is a suggestion with confidence and rationale; you can change every target mapping before validation.")
        st.markdown("**Your paired database profile:** SQLite `Inventory` maps to Excel `tblStockMovements`; SQLite `AuditLog` has an additional `AuditId` field; SQLite `Settings` includes `SetupCompleted` and `SetupCompletedOn`, which are not in the uploaded workbook template.")


def _write_policy_for_ui(policy: str) -> str:
    if policy == "blocked":
        return "Security, settings and audit data are not bulk-imported."
    return "Operational transaction imports are disabled to protect business rules."

def render_ai() -> None:
    st.title("AI business analyst")
    st.write("Ask about sales, product performance, stock, trends, or supplier records using natural language.")
    st.info("Privacy: this feature is designed for a local Ollama model at http://localhost:11434. Your selected data and questions are sent to that local service, not to a hosted AI API. Local models have no per-request API bill or cloud quota, but speed and answer quality depend on your PC and the model.")
    names = dataset_options()
    if not names:
        st.warning("Load at least one dataset first.")
        return
    ai_default = names if HOSTED_MODE else names[:min(2, len(names))]
    selected = st.multiselect("Datasets the analyst is allowed to use", names, default=ai_default)
    with st.expander("Local AI setup", expanded=True):
        if HOSTED_MODE:
            base_url = DEFAULT_OLLAMA_URL
            st.text_input("Ollama address", value=DEFAULT_OLLAMA_URL, disabled=True,
                          help="The in-app IMS Analyst is pinned to the local Ollama service to keep business data on this PC.")
        else:
            base_url = st.text_input("Ollama address", value=DEFAULT_OLLAMA_URL,
                                     help="Only localhost / 127.0.0.1 endpoints are accepted for privacy.")
        m1, m2 = st.columns([2, 1])
        with m1:
            if "ollama_models" not in st.session_state:
                st.session_state.ollama_models = []
            model = st.selectbox("Installed model", st.session_state.ollama_models, key="ollama_model") if st.session_state.ollama_models else st.text_input("Model name", value="qwen2.5:7b", help="Enter the exact model name shown by `ollama list`.")
        with m2:
            st.write("")
            st.write("")
            if st.button("Detect local models"):
                try:
                    st.session_state.ollama_models = list_ollama_models(base_url)
                    if st.session_state.ollama_models:
                        st.success(f"Found {len(st.session_state.ollama_models)} model(s).")
                    else:
                        st.warning("Ollama is reachable, but no models are installed yet.")
                    st.rerun()
                except Exception as exc:
                    st.error(f"Could not reach Ollama: {exc}")
        st.caption("For a first test, install Ollama and a model such as qwen2.5:7b, then click Detect local models.")
    question = st.text_area("Your business question", placeholder="Example: Which products sold the most in the last 30 days? What columns support that answer?", height=100)
    if st.button("Analyze selected data", type="primary", disabled=(not selected or not question.strip())):
        frames = {name: st.session_state.datasets[name] for name in selected}
        try:
            with st.spinner("The local model is preparing a query and checking the results…"):
                response = ask_data(frames, question, model, base_url)
            st.session_state.ai_history.insert(0, {"question": question, "response": response})
            st.session_state.ai_history = st.session_state.ai_history[:10]
            log_event(f"AI analyst answered: {question[:80]}")
        except Exception as exc:
            st.error(f"AI analysis failed: {exc}")
            st.caption("Check that Ollama is running, the model name is correct, and the selected datasets have useful columns.")
    if st.session_state.ai_history:
        latest = st.session_state.ai_history[0]["response"]
        if latest.get("answer"):
            st.subheader("Analysis")
            st.write(latest["answer"])
        if latest.get("sql"):
            with st.expander("Review the read-only SQL query"):
                st.code(latest["sql"], language="sql")
        result = latest.get("result")
        if isinstance(result, pd.DataFrame) and not result.empty:
            st.subheader("Query results")
            st.dataframe(result, use_container_width=True, hide_index=True)
            numeric = result.select_dtypes(include="number").columns.tolist()
            if numeric:
                categorical = [c for c in result.columns if c not in numeric]
                if categorical:
                    chart_col = st.selectbox("Quick chart: category", categorical, key="ai_chart_category")
                    value_col = st.selectbox("Quick chart: value", numeric, key="ai_chart_value")
                    chart_df = result[[chart_col, value_col]].dropna().set_index(chart_col).head(30)
                    if not chart_df.empty:
                        st.bar_chart(chart_df)
            st.download_button("Download query results (CSV)", dataframe_to_csv_bytes(result), file_name="ai_query_results.csv", mime="text/csv")
        elif latest.get("notes"):
            st.warning(latest["notes"])
        with st.expander("Recent AI questions"):
            for item in st.session_state.ai_history:
                st.markdown(f"**Q: {item['question']}**")
                st.caption(item["response"].get("answer", "No answer returned."))


def main() -> None:
    with st.sidebar:
        st.markdown("## 🔄 IMS DataBridge")
        st.caption(f"Local data workspace · v{APP_VERSION}")
        if HOSTED_MODE:
            st.markdown("[← Return to IMS Modern](https://ims.local/index.html)")
            st.caption("Read-only IMS snapshot · local sidecar session")
        page = st.radio("Navigation", ["Overview", "Import & Inspect", "Preparation Studio", "Database & Export", "IMS Modern Integration", "AI Analyst"], label_visibility="collapsed")
        st.divider()
        st.caption(f"{len(st.session_state.datasets)} dataset(s) loaded")
        if st.button("Clear workspace", type="secondary", use_container_width=True):
            if HOSTED_MODE:
                st.session_state.datasets = {name: frame for name, frame in st.session_state.datasets.items() if name.startswith("IMS_")}
            else:
                st.session_state.datasets = {}
            st.session_state.ai_history = []
            st.session_state.pop("pending_clean", None)
            st.session_state.pop("pending_combine", None)
            st.session_state.pop("pending_conversion", None)
            log_event("Cleared non-IMS workspace datasets" if HOSTED_MODE else "Cleared in-memory workspace")
            st.rerun()
        st.caption("Clearing removes in-memory datasets only. It does not delete original files or database tables.")
    if page == "Overview":
        render_home()
    elif page == "Import & Inspect":
        render_import()
    elif page == "Preparation Studio":
        render_studio()
    elif page == "Database & Export":
        render_connect()
    elif page == "IMS Modern Integration":
        render_ims_integration()
    elif page == "AI Analyst":
        render_ai()
    st.divider()
    st.caption("IMS DataBridge is a data preparation and transfer tool. Always review important totals and keep a backup before replacing production database tables.")


if __name__ == "__main__":
    main()
