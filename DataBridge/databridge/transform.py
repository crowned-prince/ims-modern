from __future__ import annotations
from typing import Any
import pandas as pd
from .naming import safe_identifier


def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Normalize labels to unique snake_case while preserving data."""
    result = df.copy()
    used: set[str] = set()
    new_names = []
    for raw in result.columns:
        base = safe_identifier(str(raw), fallback="column")
        name, suffix = base, 2
        while name.casefold() in used:
            name = f"{base}_{suffix}"
            suffix += 1
        used.add(name.casefold())
        new_names.append(name)
    result.columns = new_names
    return result


def clean_dataframe(
    df: pd.DataFrame, *, trim_text: bool = True, drop_duplicates: bool = False,
    normalize_names: bool = False, fill_missing: str | None = None
) -> tuple[pd.DataFrame, dict[str, int]]:
    result = df.copy()
    report = {"trimmed_cells": 0, "duplicates_removed": 0, "missing_filled": 0}
    if trim_text:
        for col in result.select_dtypes(include=["object", "string"]).columns:
            original = result[col]
            converted = original.map(lambda x: x.strip() if isinstance(x, str) else x)
            report["trimmed_cells"] += int((original.fillna("__NA__") != converted.fillna("__NA__")).sum())
            result[col] = converted
    if drop_duplicates:
        before = len(result)
        try:
            result = result.drop_duplicates().reset_index(drop=True)
        except TypeError:
            # JSON imports can contain list/dict cells, which pandas cannot hash directly.
            comparable = result.apply(lambda column: column.map(lambda value: repr(value)))
            result = result.loc[~comparable.duplicated()].reset_index(drop=True)
        report["duplicates_removed"] = before - len(result)
    if fill_missing is not None:
        missing = int(result.isna().sum().sum())
        for column in result.columns:
            if result[column].isna().any():
                # A text fill value may not fit a nullable numeric/date dtype; promote only
                # affected columns to object so no existing non-missing values are lost.
                try:
                    result[column] = result[column].fillna(fill_missing)
                except (TypeError, ValueError):
                    result[column] = result[column].astype("object").where(result[column].notna(), fill_missing)
        report["missing_filled"] = missing
    if normalize_names:
        result = normalize_columns(result)
    return result, report


def convert_column(df: pd.DataFrame, column: str, target_type: str) -> tuple[pd.DataFrame, int]:
    if column not in df.columns:
        raise KeyError(f"Column not found: {column}")
    result = df.copy()
    before_missing = int(result[column].isna().sum())
    source = result[column]
    if target_type == "Text":
        converted = source.astype("string")
    elif target_type == "Integer":
        numeric = pd.to_numeric(source, errors="coerce")
        fractional = numeric.notna() & numeric.mod(1).ne(0)
        numeric = numeric.mask(fractional)
        converted = numeric.astype("Int64")
    elif target_type == "Decimal":
        converted = pd.to_numeric(source, errors="coerce")
    elif target_type == "Date":
        converted = pd.to_datetime(source, errors="coerce")
    elif target_type == "Boolean":
        mapping = {"true": True, "1": True, "yes": True, "y": True, "false": False, "0": False, "no": False, "n": False}
        converted = source.map(lambda x: mapping.get(str(x).strip().lower()) if pd.notna(x) else pd.NA).astype("boolean")
    else:
        raise ValueError(f"Unsupported type: {target_type}")
    new_missing = int(converted.isna().sum())
    result[column] = converted
    return result, max(0, new_missing - before_missing)


def combine_dataframes(
    left: pd.DataFrame, right: pd.DataFrame, mode: str, *, schema_mode: str = "Union",
    left_on: str | None = None, right_on: str | None = None, how: str = "left",
    suffixes: tuple[str, str] = ("_left", "_right")
) -> pd.DataFrame:
    if mode == "Append rows":
        if schema_mode == "Intersection":
            shared = [col for col in left.columns if col in right.columns]
            if not shared:
                raise ValueError("The datasets do not share any column names.")
            return pd.concat([left[shared], right[shared]], ignore_index=True)
        return pd.concat([left, right], ignore_index=True, sort=False)
    if mode == "Join columns":
        if not left_on or not right_on:
            raise ValueError("Choose a matching column in both datasets.")
        if left_on not in left.columns or right_on not in right.columns:
            raise ValueError("The selected matching column does not exist.")
        if how not in {"inner", "left", "right", "outer"}:
            raise ValueError("Unsupported join type.")
        return left.merge(right, left_on=left_on, right_on=right_on, how=how, suffixes=suffixes, validate=None)
    raise ValueError(f"Unsupported combine mode: {mode}")


def profile_dataframe(df: pd.DataFrame) -> dict[str, Any]:
    total = max(1, int(df.shape[0]))
    cols = []
    for col in df.columns:
        series = df[col]
        try:
            unique_count = int(series.nunique(dropna=True))
        except TypeError:
            unique_count = int(series.dropna().map(lambda value: repr(value)).nunique())
        cols.append({
            "column": str(col), "dtype": str(series.dtype),
            "missing": int(series.isna().sum()),
            "missing_pct": round(float(series.isna().sum()) / total * 100, 2),
            "unique": unique_count,
        })
    try:
        duplicate_rows = int(df.duplicated().sum()) if len(df) else 0
    except TypeError:
        duplicate_rows = int(df.astype("string").duplicated().sum()) if len(df) else 0
    return {
        "rows": int(df.shape[0]), "columns": int(df.shape[1]),
        "duplicate_rows": duplicate_rows,
        "memory_mb": round(float(df.memory_usage(deep=True).sum()) / (1024 * 1024), 2),
        "column_profile": cols,
    }
