from __future__ import annotations

import hmac
import json
from pathlib import Path
from typing import Any

import pandas as pd

HOSTED_SAFE_COLUMNS: dict[str, tuple[str, ...]] = {
    "Products": (
        "ProductID", "Barcode", "ProductName", "Category", "Brand", "SupplierID",
        "PurchasePrice", "SellingPrice", "Stock", "MinStock", "MaxStock", "Unit",
        "ExpiryDate", "Description", "Status", "CreatedDate",
    ),
    "Categories": ("CategoryID", "CategoryName", "Description"),
    "Suppliers": ("SupplierID", "SupplierName", "TotalPurchases"),
    "Customers": ("CustomerID", "CustomerName", "TotalSpent"),
    "Sales": (
        "SaleID", "InvoiceNo", "CustomerID", "SaleDate", "Subtotal", "Discount",
        "Tax", "GrandTotal", "UserID",
    ),
    "SaleDetails": (
        "SaleDetailID", "SaleID", "ProductID", "Quantity", "Price", "CostPrice",
        "Discount", "Total",
    ),
    "Purchases": ("PurchaseID", "SupplierID", "PurchaseDate", "TotalCost", "UserID"),
    "PurchaseDetails": (
        "PurchaseDetailID", "PurchaseID", "ProductID", "Quantity", "PurchasePrice", "Total",
    ),
    "Inventory": (
        "MovementID", "MovementDate", "ProductID", "MovementType", "Quantity",
        "StockAfter", "ReferenceID", "UserID",
    ),
    "Expenses": ("ExpenseID", "ExpenseDate", "Category", "Description", "Amount", "UserID"),
}

MAX_SNAPSHOT_BYTES = 32 * 1024 * 1024
MAX_SNAPSHOT_ROWS = 200_000


def load_hosted_snapshot(
    snapshot_path: str | Path,
    session_root: str | Path,
    expected_ticket: str,
    supplied_ticket: str,
) -> tuple[dict[str, pd.DataFrame], dict[str, Any]]:
    """Validate and load an IMS Modern snapshot as named pandas datasets.

    This loader accepts only the allowlisted business tables and only the
    allowlisted columns for each table. It rejects invalid/replayed-by-guess
    tickets and paths outside the app's per-session snapshot directory.
    """
    if not expected_ticket or not supplied_ticket or not hmac.compare_digest(expected_ticket, supplied_ticket):
        raise PermissionError("This DataBridge session is not authorized. Reopen it from IMS Modern.")

    root = Path(session_root).expanduser().resolve()
    source = Path(snapshot_path).expanduser().resolve()
    try:
        source.relative_to(root)
    except ValueError as exc:
        raise PermissionError("The snapshot path is outside the approved DataBridge session folder.") from exc

    if not source.is_file():
        raise FileNotFoundError("The IMS Modern snapshot is missing. Close DataBridge and reopen it from IMS Modern.")
    size = source.stat().st_size
    if size > MAX_SNAPSHOT_BYTES:
        raise ValueError("The IMS Modern snapshot exceeds the 32 MB session limit.")

    payload = json.loads(source.read_text(encoding="utf-8"))
    if not isinstance(payload, dict) or not isinstance(payload.get("tables"), dict):
        raise ValueError("The snapshot must contain a tables object.")

    datasets: dict[str, pd.DataFrame] = {}
    total_rows = 0
    for table_name, records in payload["tables"].items():
        if table_name not in HOSTED_SAFE_COLUMNS:
            continue
        if not isinstance(records, list):
            raise ValueError(f"Snapshot table {table_name} is not a row list.")
        total_rows += len(records)
        if total_rows > MAX_SNAPSHOT_ROWS:
            raise ValueError("The IMS Modern snapshot exceeds the 200,000-row safety limit.")
        columns = HOSTED_SAFE_COLUMNS[table_name]
        if len(columns) > 80:
            raise ValueError(f"Snapshot table {table_name} has too many columns.")
        if any(not isinstance(row, dict) for row in records):
            raise ValueError(f"Snapshot table {table_name} contains an invalid record.")
        # Supplying the column list discards any unexpected field, even if a
        # modified local snapshot attempts to include user/contact credentials.
        datasets[f"IMS_{table_name}"] = pd.DataFrame(records, columns=columns)

    if not datasets:
        raise ValueError("The snapshot did not contain any approved IMS business tables.")

    info = {
        "createdAt": str(payload.get("createdAt", "")),
        "source": str(payload.get("source", "IMS Modern")),
        "tables": len(datasets),
        "rows": total_rows,
    }
    return datasets, info
