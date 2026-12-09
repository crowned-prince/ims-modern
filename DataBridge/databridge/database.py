from __future__ import annotations
from typing import Any
import pandas as pd
from sqlalchemy import MetaData, Table, create_engine, inspect, select, text
from sqlalchemy.engine import Engine
from sqlalchemy.exc import SQLAlchemyError

SUPPORTED_HINTS = "SQLite, PostgreSQL, MySQL/MariaDB, and SQL Server (with the matching driver installed)"


def make_engine(url: str) -> Engine:
    url = (url or "").strip()
    if not url:
        raise ValueError("Enter a SQLAlchemy database URL.")
    if "\n" in url or "\r" in url:
        raise ValueError("The database URL contains an invalid line break.")
    return create_engine(url, pool_pre_ping=True, future=True)


def test_connection(engine: Engine) -> str:
    with engine.connect() as connection:
        value = connection.execute(text("SELECT 1")).scalar_one()
    if value != 1:
        raise RuntimeError("The database returned an unexpected test result.")
    return "Connection successful."


def list_tables(engine: Engine) -> list[dict[str, str | None]]:
    inspector = inspect(engine)
    result = []
    for schema in inspector.get_schema_names() if engine.dialect.name not in {"sqlite"} else [None]:
        try:
            for table in inspector.get_table_names(schema=schema):
                result.append({"schema": schema, "table": table})
        except SQLAlchemyError:
            continue
    return result


def read_table(engine: Engine, table_name: str, schema: str | None = None, row_limit: int = 250_000) -> pd.DataFrame:
    inspector = inspect(engine)
    if table_name not in inspector.get_table_names(schema=schema):
        raise ValueError("That table was not found in the selected database/schema.")
    # Reflect the selected table and apply LIMIT in SQL rather than reading it all first.
    metadata = MetaData()
    table = Table(table_name, metadata, schema=schema, autoload_with=engine)
    statement = select(table).limit(int(row_limit))
    with engine.connect() as connection:
        return pd.read_sql_query(statement, connection)


def write_table(
    df: pd.DataFrame, engine: Engine, table_name: str, *, if_exists: str = "fail",
    chunksize: int = 5_000
) -> int:
    import re
    table_name = (table_name or "").strip()
    if not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]{0,62}", table_name):
        raise ValueError("Table name must start with a letter/underscore and contain only letters, numbers, or underscores (max 63 characters).")
    if if_exists not in {"fail", "replace", "append"}:
        raise ValueError("Choose fail, replace, or append.")
    if df.columns.duplicated().any():
        raise ValueError("Column names must be unique before exporting to SQL.")
    safe_df = df.copy()
    safe_df.columns = [str(c) for c in safe_df.columns]
    safe_df.to_sql(table_name, engine, if_exists=if_exists, index=False, chunksize=chunksize)
    return len(safe_df)
