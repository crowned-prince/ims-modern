from __future__ import annotations

"""Read-only diagnostics for the actual IMS Modern workbook/SQLite pair.

This module never changes either supplied database. It discovers schema, compares
paired stores, and runs application-level relationship checks for the SQLite schema
(which currently does not declare SQL FOREIGN KEY constraints).
"""

from pathlib import Path
import re
import sqlite3
from typing import Any
from urllib.parse import quote

import pandas as pd

from .ims_modern import TABLE_PROFILES, identify_ims_table


SQLITE_TABLE_BY_ENTITY: dict[str, str] = {
    "users": "Users",
    "products": "Products",
    "categories": "Categories",
    "suppliers": "Suppliers",
    "customers": "Customers",
    "sales": "Sales",
    "sale_details": "SaleDetails",
    "purchases": "Purchases",
    "purchase_details": "PurchaseDetails",
    "stock_movements": "Inventory",
    "expenses": "Expenses",
    "settings": "Settings",
    "audit_log": "AuditLog",
}

# Credentials, local application settings, and the audit ledger are intentionally not
# transferred into another runtime by the one-click SQLite -> workbook snapshot.
PROTECTED_SNAPSHOT_ENTITIES = {"users", "settings", "audit_log"}
MAX_PREVIEW_ROWS = 250_000


def _quoted(identifier: str) -> str:
    if not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", identifier):
        raise ValueError(f"Unsafe SQLite identifier: {identifier!r}")
    return '"' + identifier.replace('"', '""') + '"'


def _connect_read_only(path: str | Path) -> sqlite3.Connection:
    resolved = Path(path).expanduser().resolve()
    if not resolved.is_file():
        raise FileNotFoundError(f"SQLite file not found: {resolved}")
    # URI mode=ro prevents accidental writes from this diagnostic layer. URI-escape
    # reserved characters such as spaces, # and ? so valid Windows/user paths work.
    encoded_path = quote(resolved.as_posix(), safe="/:")
    return sqlite3.connect(f"file:{encoded_path}?mode=ro", uri=True, timeout=15)


def inspect_ims_sqlite(path: str | Path, *, preview_limit: int = MAX_PREVIEW_ROWS) -> dict[str, Any]:
    """Inspect one SQLite copy without modifying it; return schema, counts and safe frames."""
    conn = _connect_read_only(path)
    try:
        integrity = [str(row[0]) for row in conn.execute("PRAGMA integrity_check").fetchall()]
        fk_check = conn.execute("PRAGMA foreign_key_check").fetchall()
        table_names = [str(row[0]) for row in conn.execute(
            "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' ORDER BY name"
        )]
        tables: dict[str, dict[str, Any]] = {}
        frames: dict[str, pd.DataFrame] = {}
        entity_to_table: dict[str, str] = {}
        for table_name in table_names:
            qtable = _quoted(table_name)
            columns = conn.execute(f"PRAGMA table_info({qtable})").fetchall()
            col_names = [str(row[1]) for row in columns]
            count = int(conn.execute(f"SELECT COUNT(*) FROM {qtable}").fetchone()[0])
            tables[table_name] = {
                "columns": col_names,
                "column_info": [
                    {"name": str(row[1]), "type": str(row[2] or ""), "not_null": bool(row[3]),
                     "default": row[4], "primary_key_order": int(row[5])}
                    for row in columns
                ],
                "row_count": count,
            }
            entity_profile = identify_ims_table(table_name)
            if entity_profile:
                entity_to_table[entity_profile.entity] = table_name
                if entity_profile.entity == "settings" and "SettingKey" in col_names:
                    # Keys are useful for schema reconciliation; values can contain local
                    # paths, remembered user names, or configuration, so never retain them.
                    tables[table_name]["setting_keys"] = [
                        str(row[0]) for row in conn.execute(f"SELECT SettingKey FROM {qtable}").fetchall()
                        if row[0] is not None and str(row[0]).strip()
                    ]
                if entity_profile.entity not in PROTECTED_SNAPSHOT_ENTITIES:
                    query = f"SELECT * FROM {qtable} LIMIT ?"
                    frames[entity_profile.entity] = pd.read_sql_query(query, conn, params=(int(preview_limit),))
        foreign_key_count = sum(
            len(conn.execute(f"PRAGMA foreign_key_list({_quoted(name)})").fetchall())
            for name in table_names
        )
        return {
            "integrity": integrity,
            "foreign_key_violations": len(fk_check),
            "declared_foreign_key_count": int(foreign_key_count),
            "tables": tables,
            "frames": frames,
            "entity_to_table": entity_to_table,
            "table_names": table_names,
            "preview_limit": int(preview_limit),
        }
    finally:
        conn.close()


def compare_ims_workbook_sqlite(workbook_tables: dict[str, Any], sqlite_info: dict[str, Any]) -> pd.DataFrame:
    """Compare actual Excel ListObjects with their actual SQLite table counterparts."""
    output: list[dict[str, Any]] = []
    sqlite_tables = sqlite_info.get("tables", {})
    for profile in TABLE_PROFILES:
        workbook_item = workbook_tables.get(profile.table_name)
        sqlite_name = SQLITE_TABLE_BY_ENTITY[profile.entity]
        sqlite_item = sqlite_tables.get(sqlite_name)
        excel_cols = list(workbook_item.frame.columns) if workbook_item is not None else []
        sql_cols = list(sqlite_item["columns"]) if sqlite_item is not None else []
        excel_norm = {str(c).casefold(): str(c) for c in excel_cols}
        sql_norm = {str(c).casefold(): str(c) for c in sql_cols}
        excel_only = [excel_norm[k] for k in excel_norm.keys() - sql_norm.keys()]
        sql_only = [sql_norm[k] for k in sql_norm.keys() - excel_norm.keys()]
        if workbook_item is None or sqlite_item is None:
            status = "TABLE MISSING"
        elif not excel_only and not sql_only:
            status = "SCHEMA MATCH"
        elif not excel_only and sql_only == ["AuditId"]:
            status = "SAFE EXTRA SQL KEY"
        else:
            status = "SCHEMA DIFFERENCE"
        if profile.entity == "settings" and workbook_item is not None and sqlite_item is not None:
            excel_keys = set(workbook_item.metadata.get("setting_keys", []))
            sql_keys = set(sqlite_item.get("setting_keys", []))
            sql_only_keys = sorted(sql_keys - excel_keys)
            excel_only_keys = sorted(excel_keys - sql_keys)
            if sql_only_keys or excel_only_keys:
                status = "SETTING KEY DIFFERENCE"
        else:
            sql_only_keys = []
            excel_only_keys = []
        output.append({
            "Excel table": profile.table_name,
            "SQLite table": sqlite_name,
            "Excel rows": (workbook_item.record_count or len(workbook_item.frame)) if workbook_item is not None else None,
            "SQLite rows": sqlite_item["row_count"] if sqlite_item is not None else None,
            "Excel-only columns": ", ".join(excel_only),
            "SQLite-only columns": ", ".join(sql_only),
            "SQLite-only setting keys": ", ".join(sql_only_keys),
            "Excel-only setting keys": ", ".join(excel_only_keys),
            "Result": status,
        })
    return pd.DataFrame(output)


def validate_ims_sqlite(path: str | Path) -> pd.DataFrame:
    """Run structural and cross-table consistency checks against a read-only SQLite copy."""
    conn = _connect_read_only(path)
    issues: list[dict[str, str]] = []

    def add(severity: str, code: str, table: str, message: str) -> None:
        issues.append({"Severity": severity, "Code": code, "Table": table, "Message": message})

    def columns(table: str) -> set[str]:
        exists = conn.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name=?", (table,)).fetchone()
        if not exists:
            return set()
        return {str(r[1]) for r in conn.execute(f"PRAGMA table_info({_quoted(table)})").fetchall()}

    def scalar_count(sql: str) -> int:
        return int(conn.execute(sql).fetchone()[0])

    def check_reference(child_table: str, child_column: str, parent_table: str, parent_column: str,
                        *, allow_blank: bool = True, label: str | None = None) -> None:
        if not {child_column}.issubset(columns(child_table)) or not {parent_column}.issubset(columns(parent_table)):
            return
        blank_filter = "" if allow_blank else f" OR c.{_quoted(child_column)} IS NULL OR TRIM(CAST(c.{_quoted(child_column)} AS TEXT)) = ''"
        sql = (
            f"SELECT COUNT(*) FROM {_quoted(child_table)} c "
            f"WHERE (c.{_quoted(child_column)} IS NOT NULL AND TRIM(CAST(c.{_quoted(child_column)} AS TEXT)) <> ''{blank_filter}) "
            f"AND NOT EXISTS (SELECT 1 FROM {_quoted(parent_table)} p WHERE "
            f"LOWER(TRIM(CAST(p.{_quoted(parent_column)} AS TEXT))) = "
            f"LOWER(TRIM(CAST(c.{_quoted(child_column)} AS TEXT))))"
        )
        bad = scalar_count(sql)
        if bad:
            add("ERROR", "BROKEN_REFERENCE", child_table,
                f"{bad} record(s) have a {label or child_column} value that does not match {parent_table}.{parent_column}.")

    try:
        integrity = [str(row[0]) for row in conn.execute("PRAGMA integrity_check").fetchall()]
        if integrity == ["ok"]:
            add("PASS", "SQLITE_INTEGRITY_OK", "SQLite", "SQLite integrity_check passed.")
        else:
            add("ERROR", "SQLITE_INTEGRITY_FAILED", "SQLite", "SQLite integrity_check reported: " + "; ".join(integrity[:5]))

        declared_fk = sum(
            len(conn.execute(f"PRAGMA foreign_key_list({_quoted(t)})").fetchall())
            for (t,) in conn.execute("SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%'")
        )
        if declared_fk == 0:
            add("WARNING", "NO_DECLARED_FOREIGN_KEYS", "SQLite", "This database declares no SQL foreign-key constraints. DataBridge checked key relationships separately; keep that validation enabled on future imports.")
        fk_violations = conn.execute("PRAGMA foreign_key_check").fetchall()
        if fk_violations:
            add("ERROR", "SQLITE_FOREIGN_KEY_VIOLATION", "SQLite", f"SQLite reported {len(fk_violations)} declared foreign-key violation(s).")

        # IMS Modern's actual relations, including the Products.Category display-name link.
        relation_specs = [
            ("Products", "Category", "Categories", "CategoryName", False, "category"),
            ("Products", "SupplierID", "Suppliers", "SupplierID", True, "supplier"),
            ("Inventory", "ProductID", "Products", "ProductID", False, "product"),
            ("Inventory", "UserID", "Users", "UserID", True, "user"),
            ("Sales", "CustomerID", "Customers", "CustomerID", True, "customer"),
            ("Sales", "UserID", "Users", "UserID", True, "user"),
            ("SaleDetails", "SaleID", "Sales", "SaleID", False, "sale"),
            ("SaleDetails", "ProductID", "Products", "ProductID", False, "product"),
            ("Purchases", "SupplierID", "Suppliers", "SupplierID", False, "supplier"),
            ("Purchases", "UserID", "Users", "UserID", True, "user"),
            ("PurchaseDetails", "PurchaseID", "Purchases", "PurchaseID", False, "purchase"),
            ("PurchaseDetails", "ProductID", "Products", "ProductID", False, "product"),
            ("Expenses", "UserID", "Users", "UserID", True, "user"),
        ]
        for child, child_col, parent, parent_col, allow_blank, label in relation_specs:
            if columns(child) and columns(parent):
                check_reference(child, child_col, parent, parent_col, allow_blank=allow_blank, label=label)

        if {"ProductID", "Stock"}.issubset(columns("Products")) and {"ProductID", "StockAfter", "MovementDate"}.issubset(columns("Inventory")):
            mismatches = scalar_count(
                'SELECT COUNT(*) FROM "Products" p WHERE EXISTS '
                '(SELECT 1 FROM "Inventory" i WHERE i."ProductID"=p."ProductID") AND '
                'ABS(COALESCE(CAST(p."Stock" AS REAL),0) - COALESCE((SELECT CAST(i."StockAfter" AS REAL) '
                'FROM "Inventory" i WHERE i."ProductID"=p."ProductID" '
                'ORDER BY i."MovementDate" DESC, i.rowid DESC LIMIT 1),0)) > 0.000001'
            )
            if mismatches:
                add("ERROR", "STOCK_LEDGER_MISMATCH", "Products / Inventory", f"{mismatches} product(s) have a current Stock value that differs from the latest stock-ledger StockAfter value.")
            else:
                add("PASS", "STOCK_LEDGER_MATCH", "Products / Inventory", "Current product stock agrees with the latest recorded stock movement for products with movements.")

        if {"PurchasePrice", "SellingPrice", "MinStock", "MaxStock", "Stock"}.issubset(columns("Products")):
            negative = scalar_count('SELECT COUNT(*) FROM "Products" WHERE COALESCE(CAST("PurchasePrice" AS REAL),0)<0 OR COALESCE(CAST("SellingPrice" AS REAL),0)<0 OR COALESCE(CAST("MinStock" AS REAL),0)<0 OR COALESCE(CAST("MaxStock" AS REAL),0)<0 OR COALESCE(CAST("Stock" AS REAL),0)<0')
            if negative:
                add("ERROR", "NEGATIVE_PRODUCT_VALUE", "Products", f"{negative} product(s) contain negative price or stock values.")
            bad_thresholds = scalar_count('SELECT COUNT(*) FROM "Products" WHERE CAST("MaxStock" AS REAL)<CAST("MinStock" AS REAL)')
            if bad_thresholds:
                add("ERROR", "INVALID_STOCK_LIMITS", "Products", f"{bad_thresholds} product(s) have MaxStock below MinStock.")
            below_cost = scalar_count('SELECT COUNT(*) FROM "Products" WHERE CAST("SellingPrice" AS REAL)<CAST("PurchasePrice" AS REAL)')
            if below_cost:
                add("WARNING", "SELLING_BELOW_COST", "Products", f"{below_cost} product(s) have SellingPrice below PurchasePrice. Confirm this is intentional.")

        if {"Barcode"}.issubset(columns("Products")):
            dup_barcode = scalar_count('SELECT COUNT(*) FROM (SELECT LOWER(TRIM("Barcode")) FROM "Products" WHERE TRIM(COALESCE("Barcode",\'\'))<>\'\' GROUP BY LOWER(TRIM("Barcode")) HAVING COUNT(*)>1)')
            if dup_barcode:
                add("ERROR", "DUPLICATE_BARCODE", "Products", f"{dup_barcode} duplicate non-empty barcode value(s) were found.")

        if {"CategoryName"}.issubset(columns("Categories")):
            dup_cat = scalar_count('SELECT COUNT(*) FROM (SELECT LOWER(TRIM("CategoryName")) FROM "Categories" WHERE TRIM(COALESCE("CategoryName",\'\'))<>\'\' GROUP BY LOWER(TRIM("CategoryName")) HAVING COUNT(*)>1)')
            if dup_cat:
                add("ERROR", "DUPLICATE_CATEGORY_NAME", "Categories", f"{dup_cat} duplicate category name(s) were found.")

        if not issues:
            add("PASS", "NO_ISSUES", "SQLite", "No issues were detected by the available IMS checks.")
        return pd.DataFrame(issues, columns=["Severity", "Code", "Table", "Message"])
    finally:
        conn.close()


def safe_workspace_frames(sqlite_info: dict[str, Any]) -> dict[str, pd.DataFrame]:
    """Return non-sensitive business tables suitable for the user's DataBridge workspace."""
    frames = sqlite_info.get("frames", {})
    return {
        entity: frame.copy()
        for entity, frame in frames.items()
        if entity not in PROTECTED_SNAPSHOT_ENTITIES
    }
