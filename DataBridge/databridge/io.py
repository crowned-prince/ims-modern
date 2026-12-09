from __future__ import annotations
from io import BytesIO
from pathlib import Path
from typing import BinaryIO
import json
import pandas as pd

SUPPORTED_EXTENSIONS = {".csv", ".txt", ".xlsx", ".xls", ".xlsm", ".json", ".parquet"}
EXCEL_MAX_ROWS = 1_048_576
EXCEL_MAX_COLUMNS = 16_384


def read_upload(uploaded_file: BinaryIO, filename: str) -> dict[str, pd.DataFrame]:
    """Read a supported uploaded file. Excel workbooks return one frame per sheet."""
    suffix = Path(filename).suffix.lower()
    payload = uploaded_file.getvalue() if hasattr(uploaded_file, "getvalue") else uploaded_file.read()
    if suffix not in SUPPORTED_EXTENSIONS:
        raise ValueError(f"Unsupported file type '{suffix or 'unknown'}'. Use CSV, TXT, XLSX, XLSM, XLS, JSON, or Parquet.")
    stream = BytesIO(payload)
    if suffix in {".csv", ".txt"}:
        try:
            frame = pd.read_csv(stream, sep=None, engine="python", encoding_errors="replace", on_bad_lines="warn")
        except Exception:
            stream.seek(0)
            frame = pd.read_csv(stream, encoding_errors="replace", on_bad_lines="warn")
        return {Path(filename).stem or "data": frame}
    if suffix in {".xlsx", ".xls", ".xlsm"}:
        engine = "xlrd" if suffix == ".xls" else "openpyxl"
        sheets = pd.read_excel(stream, sheet_name=None, engine=engine)
        if not sheets:
            raise ValueError("No worksheets were found in this workbook.")
        return {str(name): frame for name, frame in sheets.items()}
    if suffix == ".json":
        try:
            frame = pd.read_json(stream)
        except ValueError:
            stream.seek(0)
            frame = pd.read_json(stream, lines=True)
        if isinstance(frame, pd.Series):
            frame = frame.to_frame()
        return {Path(filename).stem or "data": frame}
    if suffix == ".parquet":
        return {Path(filename).stem or "data": pd.read_parquet(stream)}
    raise ValueError("Unsupported file type.")


def dataframe_to_excel_bytes(df: pd.DataFrame, sheet_name: str = "Data") -> bytes:
    if len(df) + 1 > EXCEL_MAX_ROWS or len(df.columns) > EXCEL_MAX_COLUMNS:
        raise ValueError("This dataset exceeds Excel worksheet limits. Export as CSV or SQL instead.")
    output = BytesIO()
    export_df = df.copy()
    # Excel cells cannot store timezone-aware timestamps; preserve their exact offset as ISO text.
    for column in export_df.columns:
        if isinstance(export_df[column].dtype, pd.DatetimeTZDtype):
            export_df[column] = export_df[column].map(lambda value: value.isoformat() if pd.notna(value) else None)
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        export_df.to_excel(writer, sheet_name=sheet_name[:31] or "Data", index=False)
    return output.getvalue()


def dataframe_to_csv_bytes(df: pd.DataFrame) -> bytes:
    return df.to_csv(index=False).encode("utf-8-sig")
