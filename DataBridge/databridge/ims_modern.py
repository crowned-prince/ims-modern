from __future__ import annotations

"""Runtime schema discovery and guarded integration helpers for IMS Modern.

The public IMS Modern documentation describes 13 Excel ListObject names but the
workbook columns are deliberately discovered from the selected copy at runtime.
No private/business data is bundled in this integration profile.
"""

from dataclasses import dataclass, field
from difflib import SequenceMatcher
from io import BytesIO
import json
import math
import re
import zipfile
from typing import Any, Iterable

import pandas as pd

try:
    from openpyxl import load_workbook
    from openpyxl.utils.cell import range_boundaries
except ImportError:  # pragma: no cover - reported to the UI by the caller
    load_workbook = None
    range_boundaries = None


@dataclass(frozen=True)
class TableProfile:
    table_name: str
    worksheet: str
    purpose: str
    write_policy: str
    entity: str


TABLE_PROFILES: tuple[TableProfile, ...] = (
    TableProfile("tblUsers", "Users", "Sign-in accounts and roles", "blocked", "users"),
    TableProfile("tblProducts", "Products", "Product catalogue and stock fields", "master", "products"),
    TableProfile("tblCategories", "Categories", "Product category catalogue", "master", "categories"),
    TableProfile("tblSuppliers", "Suppliers", "Supplier directory", "master", "suppliers"),
    TableProfile("tblCustomers", "Customers", "Customer directory", "master", "customers"),
    TableProfile("tblSales", "Sales", "Sales invoice headers", "transaction", "sales"),
    TableProfile("tblSaleDetails", "SaleDetails", "Sales invoice lines", "transaction", "sale_details"),
    TableProfile("tblPurchases", "Purchases", "Purchase headers", "transaction", "purchases"),
    TableProfile("tblPurchaseDetails", "PurchaseDetails", "Purchase lines", "transaction", "purchase_details"),
    TableProfile("tblStockMovements", "Inventory", "Inventory movement ledger", "transaction", "stock_movements"),
    TableProfile("tblExpenses", "Expenses", "Operating expenses", "transaction", "expenses"),
    TableProfile("tblSettings", "Settings", "Store and numbering settings", "blocked", "settings"),
    TableProfile("tblAuditLog", "AuditLog", "Activity and audit history", "blocked", "audit_log"),
)

PROFILE_BY_NAME = {p.table_name.casefold(): p for p in TABLE_PROFILES}
PROFILE_BY_ENTITY = {p.entity: p for p in TABLE_PROFILES}

# Direct imports are limited to independent master-data tables. Transaction rows
# should be created by IMS Modern so stock, totals, numbering, and audit events stay in sync.
SAFE_MASTER_ENTITIES = {"products", "categories", "suppliers", "customers"}

TABLE_ALIASES: dict[str, set[str]] = {
    "users": {"users", "tblusers", "user", "accounts", "staff_accounts"},
    "products": {"products", "tblproducts", "product", "items", "item_master", "product_master", "catalogue", "catalog"},
    "categories": {"categories", "tblcategories", "category", "product_categories"},
    "suppliers": {"suppliers", "tblsuppliers", "supplier", "vendors", "vendor"},
    "customers": {"customers", "tblcustomers", "customer", "clients"},
    "sales": {"sales", "tblsales", "sale", "invoices", "invoice_headers", "sales_headers"},
    "sale_details": {"saledetails", "tblsaledetails", "sale_details", "sales_details", "sale_items", "invoice_lines", "invoice_items"},
    "purchases": {"purchases", "tblpurchases", "purchase", "purchase_headers", "purchase_orders"},
    "purchase_details": {"purchasedetails", "tblpurchasedetails", "purchase_details", "purchase_items", "purchase_lines"},
    "stock_movements": {"stockmovements", "tblstockmovements", "stock_movements", "inventory", "inventory_movements", "stock_ledger"},
    "expenses": {"expenses", "tblexpenses", "expense"},
    "settings": {"settings", "tblsettings", "store_settings", "app_settings"},
    "audit_log": {"auditlog", "tblauditlog", "audit_log", "activity_log", "logs"},
}

# Shared concepts power semantic column matching. Context-specific "name" and "id"
# labels are resolved using the selected IMS table, not guessed globally.
COLUMN_ALIASES: dict[str, set[str]] = {
    "product_id": {"productid", "itemid", "productcode", "itemcode", "skuid", "sku", "stockcode"},
    "product_name": {"productname", "itemname", "producttitle", "itemtitle", "product", "item"},
    "barcode": {"barcode", "barcodevalue", "ean", "upc", "gtin", "barcodenumber"},
    "category_id": {"categoryid", "catid", "productcategoryid"},
    "category_name": {"categoryname", "categorytitle", "categorylabel", "category"},
    "supplier_id": {"supplierid", "vendorid"},
    "supplier_name": {"suppliername", "vendorname", "supplier", "vendor"},
    "customer_id": {"customerid", "clientid"},
    "customer_name": {"customername", "clientname", "customer", "client"},
    "brand": {"brand", "brandname", "manufacturer"},
    "unit": {"unit", "uom", "unitofmeasure", "measureunit"},
    "purchase_price": {"purchaseprice", "buyprice", "buyingprice", "cost", "costprice", "unitcost", "purchasecost"},
    "selling_price": {"sellingprice", "saleprice", "retailprice", "unitprice", "sellingrate"},
    "current_stock": {"currentstock", "stockonhand", "onhand", "onhandqty", "qtyonhand", "availableqty", "quantityonhand", "stockqty", "stockquantity", "currentqty"},
    "opening_stock": {"openingstock", "initialstock", "openingquantity", "startingstock"},
    "reorder_level": {"reorderlevel", "reorderpoint", "minimumstock", "minstock", "stocklimit", "lowstocklevel"},
    "quantity": {"quantity", "qty", "units", "quantitysold", "quantitypurchased", "quantityreceived", "orderedqty"},
    "invoice_number": {"invoicenumber", "invoiceno", "invoicenum", "billnumber", "billno", "receiptno"},
    "transaction_date": {"date", "transactiondate", "saledate", "purchasedate", "invoicedate", "billdate", "orderdate"},
    "expiry_date": {"expirydate", "expirationdate", "bestbefore"},
    "email": {"email", "emailaddress", "mail"},
    "phone": {"phone", "phonenumber", "mobile", "mobilenumber", "contactnumber"},
    "address": {"address", "streetaddress", "location"},
    "description": {"description", "details", "notes", "remarks", "note"},
    "status": {"status", "isactive", "active", "productstatus"},
    "tax_rate": {"tax", "taxrate", "taxpercent", "taxpercentage", "gst", "gstpercent"},
    "discount": {"discount", "discountamount", "discountvalue", "discountpercent"},
    "subtotal": {"subtotal", "sub_total", "netamount"},
    "total": {"total", "totalamount", "grandtotal", "invoicetotal", "linetotal", "amount"},
    "created_at": {"createdat", "createdon", "datecreated"},
    "updated_at": {"updatedat", "updatedon", "modifiedat", "lastmodified"},
    "reference": {"reference", "referenceno", "ref", "refno"},
}

CONTEXTUAL_CONCEPTS: dict[str, dict[str, str]] = {
    "products": {"name": "product_name", "id": "product_id", "code": "product_id", "price": "selling_price", "stock": "current_stock"},
    "categories": {"name": "category_name", "id": "category_id"},
    "suppliers": {"name": "supplier_name", "id": "supplier_id"},
    "customers": {"name": "customer_name", "id": "customer_id"},
    "sales": {"id": "invoice_number", "number": "invoice_number", "date": "transaction_date"},
    "purchases": {"id": "invoice_number", "number": "invoice_number", "date": "transaction_date"},
}

REQUIRED_CONCEPTS: dict[str, tuple[str, ...]] = {
    "products": ("product_name",),
    "categories": ("category_name",),
    "suppliers": ("supplier_name",),
    "customers": ("customer_name",),
}

NUMERIC_NONNEGATIVE_CONCEPTS = {
    "purchase_price", "selling_price", "current_stock", "opening_stock", "reorder_level",
    "quantity", "subtotal", "total", "discount", "tax_rate"
}

UNIQUE_CONCEPTS_BY_ENTITY: dict[str, tuple[str, ...]] = {
    "products": ("product_id", "barcode"),
    "categories": ("category_id", "category_name"),
    "suppliers": ("supplier_id",),
    "customers": ("customer_id",),
}

# IMS Modern's actual string primary-key conventions. These IDs are generated only
# for missing master-data IDs; existing user-provided IDs are preserved and validated.
MASTER_PRIMARY_KEYS: dict[str, tuple[str, str]] = {
    "products": ("ProductID", "PRD"),
    "categories": ("CategoryID", "CAT"),
    "suppliers": ("SupplierID", "SUP"),
    "customers": ("CustomerID", "CUS"),
}

SQLITE_TABLE_BY_ENTITY: dict[str, str] = {
    "users": "Users", "products": "Products", "categories": "Categories",
    "suppliers": "Suppliers", "customers": "Customers", "sales": "Sales",
    "sale_details": "SaleDetails", "purchases": "Purchases",
    "purchase_details": "PurchaseDetails", "stock_movements": "Inventory",
    "expenses": "Expenses", "settings": "Settings", "audit_log": "AuditLog",
}


@dataclass
class WorkbookTable:
    table_name: str
    worksheet: str
    frame: pd.DataFrame
    record_count: int = 0
    metadata: dict[str, Any] = field(default_factory=dict)


def _token(value: Any) -> str:
    text = str(value or "").strip()
    # Split camelCase before stripping separators.
    text = re.sub(r"([a-z0-9])([A-Z])", r"\1 \2", text)
    text = text.casefold()
    text = re.sub(r"[^a-z0-9]+", "", text)
    return text


def _entity_for_table(table_name: str) -> str | None:
    token = _token(table_name)
    for entity, aliases in TABLE_ALIASES.items():
        if token in {_token(x) for x in aliases}:
            return entity
    # Known Excel table names are canonical even when their token form differs.
    profile = PROFILE_BY_NAME.get(str(table_name).casefold())
    return profile.entity if profile else None


def identify_ims_table(table_name: str) -> TableProfile | None:
    profile = PROFILE_BY_NAME.get(str(table_name).casefold())
    if profile:
        return profile
    entity = _entity_for_table(table_name)
    return PROFILE_BY_ENTITY.get(entity) if entity else None


def read_ims_workbook_tables(payload: bytes, filename: str) -> dict[str, WorkbookTable]:
    """Read named Excel tables from an uploaded IMS workbook without modifying it."""
    if load_workbook is None:
        raise RuntimeError("openpyxl is required to inspect an IMS workbook.")
    suffix = filename.lower().rsplit(".", 1)[-1] if "." in filename else ""
    if suffix not in {"xlsm", "xlsx"}:
        raise ValueError("Choose the IMS Modern .xlsm or .xlsx workbook copy.")
    try:
        workbook = load_workbook(BytesIO(payload), data_only=True, read_only=False, keep_vba=(suffix == "xlsm"))
    except Exception as exc:
        raise ValueError(f"The workbook could not be opened: {exc}") from exc
    found: dict[str, WorkbookTable] = {}
    try:
        for worksheet in workbook.worksheets:
            for table_name, table in worksheet.tables.items():
                # Openpyxl's table collection may expose either a table object or ref.
                table_ref = getattr(table, "ref", None) or str(table)
                min_col, min_row, max_col, max_row = range_boundaries(table_ref)
                headers = [worksheet.cell(min_row, col).value for col in range(min_col, max_col + 1)]
                if not any(h is not None and str(h).strip() for h in headers):
                    continue
                safe_headers = []
                for idx, header in enumerate(headers, start=1):
                    safe_headers.append(str(header).strip() if header is not None and str(header).strip() else f"Column_{idx}")
                rows: list[list[Any]] = []
                for row_no in range(min_row + 1, max_row + 1):
                    values = [worksheet.cell(row_no, col).value for col in range(min_col, max_col + 1)]
                    if any(value is not None and str(value).strip() != "" for value in values):
                        rows.append(values)
                frame = pd.DataFrame(rows, columns=safe_headers)
                if frame.columns.duplicated().any():
                    # Preserve duplicate headers with deterministic suffixes for safe mapping.
                    seen: dict[str, int] = {}
                    unique = []
                    for col in frame.columns:
                        seen[str(col)] = seen.get(str(col), 0) + 1
                        unique.append(str(col) if seen[str(col)] == 1 else f"{col}_{seen[str(col)]}")
                    frame.columns = unique
                record_count = len(frame)
                metadata: dict[str, Any] = {}
                profile = identify_ims_table(str(table_name))
                if profile and profile.write_policy == "blocked":
                    # Never surface credentials, audit text, remembered user values or
                    # local paths in the UI/workspace. The structural count is retained.
                    if profile.entity == "settings" and "SettingKey" in frame.columns:
                        metadata["setting_keys"] = [str(v) for v in frame["SettingKey"].dropna() if str(v).strip()]
                    frame = pd.DataFrame(columns=safe_headers)
                found[str(table_name)] = WorkbookTable(str(table_name), worksheet.title, frame, record_count, metadata)
    finally:
        workbook.close()
    return found


def _column_concept(column: str, entity: str | None = None) -> str | None:
    token = _token(column)
    if entity and token in CONTEXTUAL_CONCEPTS.get(entity, {}):
        return CONTEXTUAL_CONCEPTS[entity][token]
    for concept, aliases in COLUMN_ALIASES.items():
        if token in {_token(x) for x in aliases}:
            return concept
    return None


def _match_score(source: str, target: str, entity: str | None) -> tuple[float, str]:
    s_token, t_token = _token(source), _token(target)
    if not s_token or not t_token:
        return 0.0, "unmatched"
    if s_token == t_token:
        return 1.0, "exact header"
    source_concept = _column_concept(source, entity)
    target_concept = _column_concept(target, entity)
    if source_concept and source_concept == target_concept:
        return 0.97, f"recognized as {source_concept.replace('_', ' ')}"
    ratio = SequenceMatcher(a=s_token, b=t_token).ratio()
    # Fuzzy matching is intentionally conservative; near-equal strings only.
    if ratio >= 0.93:
        return round(ratio * 0.90, 3), "very similar header"
    return 0.0, "unmatched"


def match_columns(
    source_columns: Iterable[str], target_columns: Iterable[str], table_name: str,
    overrides: dict[str, str] | None = None,
) -> pd.DataFrame:
    """Suggest one-to-one source → target mappings with confidence and rationale."""
    sources, targets = [str(x) for x in source_columns], [str(x) for x in target_columns]
    entity = _entity_for_table(table_name)
    used_sources: set[str] = set()
    used_targets: set[str] = set()
    output: list[dict[str, Any]] = []
    overrides = overrides or {}

    # User overrides are explicit and take precedence. Invalid/duplicate targets are ignored.
    for source, target in overrides.items():
        if source in sources and target in targets and source not in used_sources and target not in used_targets:
            used_sources.add(source)
            used_targets.add(target)
            output.append({"Source column": source, "Target column": target, "Confidence": 1.0, "Match reason": "manual selection"})

    candidates: list[tuple[float, str, str, str]] = []
    for source in sources:
        if source in used_sources:
            continue
        for target in targets:
            if target in used_targets:
                continue
            score, reason = _match_score(source, target, entity)
            if score >= 0.83:
                candidates.append((score, source, target, reason))
    # Highest confidence first; one-to-one mapping prevents accidental overwrite collisions.
    for score, source, target, reason in sorted(candidates, reverse=True):
        if source in used_sources or target in used_targets:
            continue
        # Skip ambiguous candidates where the source has another almost-equal destination.
        alternatives = [c[0] for c in candidates if c[1] == source and c[2] != target and c[2] not in used_targets]
        if alternatives and abs(score - max(alternatives)) < 0.035:
            continue
        used_sources.add(source)
        used_targets.add(target)
        output.append({"Source column": source, "Target column": target, "Confidence": score, "Match reason": reason})

    for source in sources:
        if source not in used_sources:
            output.append({"Source column": source, "Target column": "", "Confidence": 0.0, "Match reason": "needs review"})
    return pd.DataFrame(output, columns=["Source column", "Target column", "Confidence", "Match reason"])



def prepare_master_import(
    source: pd.DataFrame,
    target_table: str,
    mapping: dict[str, str],
    *,
    existing: pd.DataFrame | None = None,
) -> tuple[pd.DataFrame, dict[str, str], dict[str, Any]]:
    """Copy and prepare master data, creating sequential IDs where an IMS key is absent.

    IDs follow the observed IMS Modern convention (for example PRD-00002). The
    source dataset and original workbook/database are never modified by this helper.
    """
    profile = identify_ims_table(target_table)
    prepared = source.copy(deep=True)
    prepared_mapping = dict(mapping)
    metadata: dict[str, Any] = {"generated": 0, "column": None, "prefix": None}
    if not profile or profile.entity not in MASTER_PRIMARY_KEYS or prepared.empty:
        return prepared, prepared_mapping, metadata

    pk_column, prefix = MASTER_PRIMARY_KEYS[profile.entity]
    mapped_source = next((src for src, dst in prepared_mapping.items() if dst == pk_column), None)
    if mapped_source is None:
        # Reuse an obvious ID column when one exists; otherwise add a generated field.
        candidates = [
            str(col) for col in prepared.columns
            if _column_concept(str(col), profile.entity) in {
                "product_id" if profile.entity == "products" else
                "category_id" if profile.entity == "categories" else
                "supplier_id" if profile.entity == "suppliers" else "customer_id"
            }
        ]
        mapped_source = candidates[0] if len(candidates) == 1 else None
        if mapped_source is None:
            mapped_source = f"DataBridgeGenerated{pk_column}"
            base_name = mapped_source
            suffix = 2
            while mapped_source in prepared.columns:
                mapped_source = f"{base_name}_{suffix}"
                suffix += 1
            prepared[mapped_source] = None
        prepared_mapping[mapped_source] = pk_column

    occupied: set[str] = set()
    if existing is not None and pk_column in existing.columns:
        occupied.update(str(v).strip() for v in existing[pk_column].dropna() if str(v).strip())
    occupied.update(str(v).strip() for v in prepared[mapped_source].dropna() if str(v).strip())
    pattern = re.compile(rf"^{re.escape(prefix)}-(\d+)$", re.IGNORECASE)
    maximum = 0
    for value in occupied:
        match = pattern.match(value)
        if match:
            maximum = max(maximum, int(match.group(1)))

    generated = 0
    values = prepared[mapped_source].tolist()
    for position, value in enumerate(values):
        if not _is_blank(value):
            prepared.iat[position, prepared.columns.get_loc(mapped_source)] = str(value).strip()
            continue
        while True:
            maximum += 1
            candidate = f"{prefix}-{maximum:05d}"
            if candidate not in occupied:
                break
        prepared.iat[position, prepared.columns.get_loc(mapped_source)] = candidate
        occupied.add(candidate)
        generated += 1

    metadata = {"generated": generated, "column": pk_column if generated else None, "source_column": mapped_source, "prefix": prefix}
    return prepared, prepared_mapping, metadata


def _is_blank(value: Any) -> bool:
    if value is None:
        return True
    try:
        if pd.api.types.is_scalar(value) and bool(pd.isna(value)):
            return True
    except (TypeError, ValueError):
        pass
    return isinstance(value, str) and not value.strip()


def validate_ims_import(
    source: pd.DataFrame,
    target_table: str,
    mapping: dict[str, str],
    *,
    existing: pd.DataFrame | None = None,
    required_target_columns: Iterable[str] | None = None,
    reference_tables: dict[str, pd.DataFrame] | None = None,
) -> pd.DataFrame:
    """Validate a proposed append to a detected IMS table; does not change data."""
    profile = identify_ims_table(target_table)
    if not profile:
        return pd.DataFrame([{"Severity": "ERROR", "Row": "—", "Column": "—", "Code": "UNKNOWN_TABLE", "Message": "The destination table is not recognized as an IMS Modern table."}])
    if profile.write_policy != "master":
        return pd.DataFrame([{"Severity": "ERROR", "Row": "—", "Column": "—", "Code": "WRITE_PROTECTED", "Message": _write_policy_message(profile)}])

    issues: list[dict[str, Any]] = []

    def add(severity: str, row: Any, column: str, code: str, message: str) -> None:
        issues.append({"Severity": severity, "Row": row, "Column": column, "Code": code, "Message": message})

    entity = profile.entity
    reverse = {target: source for source, target in mapping.items()}
    if source.empty:
        add("ERROR", "—", "—", "EMPTY_DATASET", "There are no rows to import.")
    for required_column in required_target_columns or ():
        if required_column not in reverse:
            add("ERROR", "—", required_column, "SQL_REQUIRED_COLUMN_UNMAPPED", "This SQL column is NOT NULL and has no default; map a source field before importing.")
        else:
            source_column = reverse[required_column]
            for idx, value in source[source_column].items():
                if _is_blank(value):
                    add("ERROR", idx + 2 if isinstance(idx, int) else idx, required_column, "SQL_REQUIRED_VALUE_MISSING", "This SQL column is NOT NULL; the incoming value is blank.")
    target_columns = list(existing.columns) if existing is not None else list(mapping.values())

    # These IMS master tables use string IDs, not auto-generated integer keys. Require
    # the actual primary-key column to be mapped and populated before any output copy.
    primary_key = MASTER_PRIMARY_KEYS.get(entity)
    if primary_key:
        pk_column = primary_key[0]
        if pk_column in target_columns:
            pk_source = reverse.get(pk_column)
            if pk_source is None:
                add("ERROR", "—", pk_column, "PRIMARY_KEY_UNMAPPED", "The IMS primary-key field must be mapped or generated before import.")
            else:
                for idx, value in source[pk_source].items():
                    if _is_blank(value):
                        add("ERROR", idx + 2 if isinstance(idx, int) else idx, pk_column, "PRIMARY_KEY_MISSING", "The IMS primary-key field cannot be blank.")

    # Required entity name must be present and mapped.
    for concept in REQUIRED_CONCEPTS.get(entity, ()):
        expected = [col for col in target_columns if _column_concept(str(col), entity) == concept]
        if not expected:
            add("ERROR", "—", "—", "REQUIRED_FIELD_UNMAPPED", f"The target table has no identifiable {concept.replace('_', ' ')} field.")
            continue
        target_col = expected[0]
        source_col = reverse.get(target_col)
        if source_col is None:
            add("ERROR", "—", target_col, "REQUIRED_FIELD_UNMAPPED", f"Map a source column to required field '{target_col}'.")
            continue
        for idx, value in source[source_col].items():
            if _is_blank(value):
                add("ERROR", idx + 2 if isinstance(idx, int) else idx, target_col, "REQUIRED_VALUE_MISSING", "Required value is blank.")

    # Numeric domains; values are checked only when the mapped target column is recognizable.
    for source_col, target_col in mapping.items():
        concept = _column_concept(target_col, entity)
        if concept in NUMERIC_NONNEGATIVE_CONCEPTS:
            numeric = pd.to_numeric(source[source_col], errors="coerce")
            nonblank = source[source_col].map(lambda v: not _is_blank(v))
            invalid = nonblank & numeric.isna()
            negative = numeric.notna() & numeric.lt(0)
            for idx in source.index[invalid]:
                add("ERROR", idx + 2 if isinstance(idx, int) else idx, target_col, "INVALID_NUMBER", "Value must be a valid numeric amount.")
            for idx in source.index[negative]:
                add("ERROR", idx + 2 if isinstance(idx, int) else idx, target_col, "NEGATIVE_VALUE", "Negative values are not allowed for this field.")
        token = _token(target_col)
        if "date" in token or concept in {"transaction_date", "expiry_date", "created_at", "updated_at"}:
            parsed = pd.to_datetime(source[source_col], errors="coerce")
            nonblank = source[source_col].map(lambda v: not _is_blank(v))
            invalid = nonblank & parsed.isna()
            for idx in source.index[invalid]:
                add("ERROR", idx + 2 if isinstance(idx, int) else idx, target_col, "INVALID_DATE", "Date value could not be parsed safely.")
        if concept == "email":
            invalid_email = source[source_col].map(
                lambda value: not _is_blank(value) and not re.fullmatch(r"[^\s@]+@[^\s@]+\.[^\s@]+", str(value).strip())
            )
            for idx in source.index[invalid_email]:
                add("WARNING", idx + 2 if isinstance(idx, int) else idx, target_col, "INVALID_EMAIL_FORMAT", "Email address does not look like a valid email format.")

    # Cross-field product checks catch common import mistakes before they enter IMS.
    if entity == "products":
        target_to_source = reverse
        min_target = next((c for c in target_columns if _token(c) in {"minstock", "minimumstock", "reorderlevel"}), None)
        max_target = next((c for c in target_columns if _token(c) == "maxstock"), None)
        if min_target in target_to_source and max_target in target_to_source:
            minimum = pd.to_numeric(source[target_to_source[min_target]], errors="coerce")
            maximum = pd.to_numeric(source[target_to_source[max_target]], errors="coerce")
            invalid_limits = minimum.notna() & maximum.notna() & maximum.lt(minimum)
            for idx in source.index[invalid_limits]:
                add("ERROR", idx + 2 if isinstance(idx, int) else idx, max_target, "MAX_STOCK_BELOW_MIN", "MaxStock must be greater than or equal to MinStock.")
        purchase_target = next((c for c in target_columns if _column_concept(str(c), entity) == "purchase_price"), None)
        selling_target = next((c for c in target_columns if _column_concept(str(c), entity) == "selling_price"), None)
        if purchase_target in target_to_source and selling_target in target_to_source:
            purchase = pd.to_numeric(source[target_to_source[purchase_target]], errors="coerce")
            selling = pd.to_numeric(source[target_to_source[selling_target]], errors="coerce")
            below_cost = purchase.notna() & selling.notna() & selling.lt(purchase)
            for idx in source.index[below_cost]:
                add("WARNING", idx + 2 if isinstance(idx, int) else idx, selling_target, "SELLING_BELOW_COST", "SellingPrice is below PurchasePrice. Confirm that this is intentional.")

    # An imported product's stock quantity must be established through IMS Modern's
    # stock workflow so the stock-movement ledger stays consistent. Zero is safe for a
    # new product; non-zero opening/current stock is rejected by this direct-table path.
    if entity == "products":
        for source_col, target_col in mapping.items():
            concept = _column_concept(target_col, entity)
            if concept in {"current_stock", "opening_stock"}:
                numeric = pd.to_numeric(source[source_col], errors="coerce")
                positive = numeric.notna() & numeric.gt(0)
                for idx in source.index[positive]:
                    add("ERROR", idx + 2 if isinstance(idx, int) else idx, target_col, "STOCK_LEDGER_REQUIRED", "Non-zero stock must be received or adjusted inside IMS Modern so stock movements and totals are recorded. Import this product with zero stock, then use IMS Modern's stock workflow.")

    # Reject duplicate IDs/barcodes inside the import and against the destination copy.
    for concept in UNIQUE_CONCEPTS_BY_ENTITY.get(entity, ()):
        target_candidates = [col for col in target_columns if _column_concept(str(col), entity) == concept]
        if not target_candidates:
            continue
        target_col = target_candidates[0]
        source_col = reverse.get(target_col)
        if not source_col:
            continue
        values = source[source_col].dropna().astype(str).str.strip()
        values = values[values.ne("")]
        duplicates = values[values.duplicated(keep=False)]
        for idx in duplicates.index.unique():
            add("ERROR", idx + 2 if isinstance(idx, int) else idx, target_col, "DUPLICATE_IN_IMPORT", f"Duplicate {concept.replace('_', ' ')} within the incoming dataset.")
        if existing is not None and target_col in existing.columns:
            existing_values = set(existing[target_col].dropna().astype(str).str.strip())
            for idx, value in source[source_col].items():
                if not _is_blank(value) and str(value).strip() in existing_values:
                    add("ERROR", idx + 2 if isinstance(idx, int) else idx, target_col, "ALREADY_EXISTS", f"This {concept.replace('_', ' ')} already exists in the target IMS copy.")

    # Check foreign-key-like master-data references when the corresponding lookup table
    # is present in the same inspected workbook/database. The check is advisory only when
    # no lookup table is available; no relation is invented from display labels.
    reference_specs = {
        "products": (("category_id", "categories"), ("category_name", "categories"), ("supplier_id", "suppliers"), ("supplier_name", "suppliers")),
    }
    for concept, reference_entity in reference_specs.get(entity, ()):
        reference_frame = (reference_tables or {}).get(reference_entity)
        source_col = next((src for src, dst in mapping.items() if _column_concept(dst, entity) == concept), None)
        if reference_frame is None or source_col is None or reference_frame.empty:
            continue
        reference_values: set[str] = set()
        for ref_col in reference_frame.columns:
            if _column_concept(str(ref_col), reference_entity) in {concept, "category_id", "category_name", "supplier_id", "supplier_name"}:
                reference_values.update(str(value).strip().casefold() for value in reference_frame[ref_col].dropna() if str(value).strip())
        if not reference_values:
            continue
        for idx, value in source[source_col].items():
            if not _is_blank(value) and str(value).strip().casefold() not in reference_values:
                add("ERROR", idx + 2 if isinstance(idx, int) else idx, source_col, "UNKNOWN_REFERENCE", f"No matching {reference_entity[:-1]} was found in the inspected IMS copy.")

    # Warn when unmapped target fields remain; they will retain Excel defaults/formulas.
    unmapped_target = [col for col in target_columns if col not in mapping.values()]
    for column in unmapped_target:
        if _column_concept(str(column), entity) in REQUIRED_CONCEPTS.get(entity, ()):
            continue
        add("WARNING", "—", str(column), "TARGET_FIELD_UNMAPPED", "No incoming field is mapped here; existing defaults/formulas will be left to Excel.")

    if not issues:
        add("PASS", "—", "—", "VALID", "No validation problems were detected. Review the mapping and target copy before import.")
    return pd.DataFrame(issues, columns=["Severity", "Row", "Column", "Code", "Message"])


def _write_policy_message(profile: TableProfile) -> str:
    if profile.write_policy == "blocked":
        return f"'{profile.table_name}' is protected. User/security, settings, and audit records must not be bulk-imported."
    return (
        f"'{profile.table_name}' contains operational transactions. Importing rows directly can bypass invoice numbering, "
        "stock updates, totals, foreign-key checks, and audit logic. Export/read is allowed; use IMS Modern to create new transactions."
    )


def can_import_table(table_name: str) -> bool:
    profile = identify_ims_table(table_name)
    return bool(profile and profile.write_policy == "master")


def _excel_value(value: Any, *, protect_formulas: bool = False) -> Any:
    if _is_blank(value):
        return None
    if isinstance(value, pd.Timestamp):
        return value.to_pydatetime()
    if hasattr(value, "item"):
        try:
            value = value.item()
        except Exception:
            pass
    if isinstance(value, (dict, list, tuple, set)):
        value = json.dumps(value, ensure_ascii=False, default=str)
    if isinstance(value, float) and not math.isfinite(value):
        return None
    if protect_formulas and isinstance(value, str) and re.match(r"^[\s\x00-\x20]*[=+\-@]", value):
        # Force untrusted text to remain a literal when assigned through Excel COM.
        return "'" + value
    return value


def _find_excel_list_object(workbook: Any, target_table: str) -> tuple[Any, Any] | tuple[None, None]:
    for worksheet in workbook.Worksheets:
        for table in worksheet.ListObjects:
            if str(table.Name).casefold() == target_table.casefold():
                return worksheet, table
    return None, None


def _excel_nonempty(value: Any) -> bool:
    if value is None:
        return False
    if isinstance(value, str):
        return bool(value.strip())
    return True


def _append_rows_via_excel_com(list_object: Any, source: pd.DataFrame, mapping: dict[str, str]) -> int:
    """Append only after the last populated table row, reusing a blank template row."""
    target_headers = [str(list_object.ListColumns(i).Name) for i in range(1, list_object.ListColumns.Count + 1)]
    validated_mapping = {src: dst for src, dst in mapping.items() if src in source.columns and dst in target_headers}
    if not validated_mapping:
        raise ValueError("No valid source-to-IMS column mappings remain.")
    if len(set(validated_mapping.values())) != len(validated_mapping):
        raise ValueError("Two source columns map to the same IMS column. Correct the mapping before import.")

    # Excel tables in the supplied template have a header plus one empty placeholder
    # row (for example A1:P2). ListRows.Count therefore is NOT the number of records.
    # Detect the final genuinely populated row to avoid creating an empty record gap.
    body = list_object.DataBodyRange
    last_populated = 0
    if body is not None:
        values = body.Value
        if len(source) and not isinstance(values, tuple):
            values = ((values,),)
        elif body.Rows.Count == 1 and isinstance(values, tuple) and values and not isinstance(values[0], tuple):
            values = (values,)
        if isinstance(values, tuple):
            for row_index, row_values in enumerate(values, start=1):
                row = row_values if isinstance(row_values, tuple) else (row_values,)
                if any(_excel_nonempty(v) for v in row):
                    last_populated = row_index

    new_total_rows = last_populated + len(source)
    header_row = int(list_object.HeaderRowRange.Row)
    first_col = int(list_object.Range.Column)
    column_count = int(list_object.ListColumns.Count)
    worksheet = list_object.Parent
    resize_range = worksheet.Range(
        worksheet.Cells(header_row, first_col),
        worksheet.Cells(header_row + new_total_rows, first_col + column_count - 1),
    )
    list_object.Resize(resize_range)

    for source_col, target_col in validated_mapping.items():
        target_index = target_headers.index(target_col) + 1
        column_range = list_object.ListColumns(target_index).DataBodyRange
        values = tuple((_excel_value(v, protect_formulas=True),) for v in source[source_col].tolist())
        column_range.Rows(last_populated + 1).Resize(len(source), 1).Value = values
    return new_total_rows


def append_to_ims_workbook_copy(
    payload: bytes,
    filename: str,
    target_table: str,
    source: pd.DataFrame,
    mapping: dict[str, str],
) -> tuple[bytes, str]:
    """Append validated master-data rows to a *new copy* via Excel COM (Windows only)."""
    if not can_import_table(target_table):
        profile = identify_ims_table(target_table)
        raise ValueError(_write_policy_message(profile) if profile else "Unknown IMS destination table.")
    if source.empty:
        raise ValueError("There are no rows to import.")
    try:
        import win32com.client  # type: ignore
    except ImportError as exc:
        raise RuntimeError("Direct Excel workbook import requires Windows with desktop Excel and pywin32 installed in the DataBridge environment.") from exc

    from pathlib import Path
    from tempfile import TemporaryDirectory

    suffix = ".xlsm" if filename.lower().endswith(".xlsm") else ".xlsx"
    output_name = f"{Path(filename).stem}_DataBridge_Updated{suffix}"
    with TemporaryDirectory(prefix="ims_databridge_") as temp_dir:
        input_path = Path(temp_dir) / f"source{suffix}"
        output_path = Path(temp_dir) / output_name
        input_path.write_bytes(payload)
        excel = None
        workbook = None
        try:
            excel = win32com.client.DispatchEx("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            excel.EnableEvents = False
            try:
                excel.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
                excel.AskToUpdateLinks = False
            except Exception:
                pass
            workbook = excel.Workbooks.Open(str(input_path), UpdateLinks=0, ReadOnly=False, AddToMru=False)
            _, list_object = _find_excel_list_object(workbook, target_table)
            if list_object is None:
                raise ValueError(f"Named Excel table '{target_table}' was not found in this workbook.")
            expected_rows = _append_rows_via_excel_com(list_object, source, mapping)
            file_format = 52 if suffix == ".xlsm" else 51
            workbook.SaveAs(str(output_path), FileFormat=file_format, AddToMru=False)
            workbook.Close(SaveChanges=False)
            workbook = None
            result = output_path.read_bytes()
            # Re-open the output as a structural check before exposing it for download.
            verified = read_ims_workbook_tables(result, output_name)
            if target_table not in verified or len(verified[target_table].frame) != expected_rows:
                raise RuntimeError("The saved workbook failed its post-save table row-count verification.")
            if suffix == ".xlsm":
                with zipfile.ZipFile(BytesIO(payload)) as original_zip, zipfile.ZipFile(BytesIO(result)) as output_zip:
                    if "xl/vbaProject.bin" in original_zip.namelist() and "xl/vbaProject.bin" not in output_zip.namelist():
                        raise RuntimeError("The output copy did not preserve the source VBA project; it is not being offered for download.")
            return result, output_name
        finally:
            if workbook is not None:
                try:
                    workbook.Close(SaveChanges=False)
                except Exception:
                    pass
            if excel is not None:
                try:
                    excel.Quit()
                except Exception:
                    pass


def prepare_sqlite_workbook_snapshot_plan(
    sqlite_frames: dict[str, pd.DataFrame],
    workbook_tables: dict[str, WorkbookTable],
    selected_tables: Iterable[str] | None = None,
) -> tuple[dict[str, pd.DataFrame], pd.DataFrame]:
    """Create a verified, column-aligned plan for a one-way SQLite -> XLSM snapshot.

    System credentials/settings/audit tables are intentionally excluded. Transaction
    tables may be copied into the new workbook as a read-only snapshot; this never
    inserts transactions into SQLite or calls IMS business workflows.
    """
    selected = set(selected_tables) if selected_tables is not None else None
    plan: dict[str, pd.DataFrame] = {}
    report: list[dict[str, Any]] = []
    for profile in TABLE_PROFILES:
        if profile.entity in {"users", "settings", "audit_log"}:
            continue
        if selected is not None and profile.table_name not in selected:
            continue
        workbook_item = workbook_tables.get(profile.table_name)
        source_frame = sqlite_frames.get(profile.entity)
        sql_table = SQLITE_TABLE_BY_ENTITY[profile.entity]
        if workbook_item is None:
            report.append({"Excel table": profile.table_name, "SQLite table": sql_table, "Rows": 0, "Status": "REVIEW — workbook table missing"})
            continue
        if source_frame is None:
            report.append({"Excel table": profile.table_name, "SQLite table": sql_table, "Rows": 0, "Status": "REVIEW — SQLite table missing"})
            continue
        source_lookup = {_token(col): str(col) for col in source_frame.columns}
        aligned: dict[str, pd.Series] = {}
        missing: list[str] = []
        for target_col in workbook_item.frame.columns:
            source_col = source_lookup.get(_token(target_col))
            if source_col is None:
                missing.append(str(target_col))
                aligned[str(target_col)] = pd.Series([None] * len(source_frame), index=source_frame.index, dtype="object")
            else:
                aligned[str(target_col)] = source_frame[source_col].copy()
        plan[profile.table_name] = pd.DataFrame(aligned, columns=list(workbook_item.frame.columns))
        if missing:
            status = "REVIEW — missing SQLite fields"
        else:
            status = "READY"
        report.append({
            "Excel table": profile.table_name,
            "SQLite table": sql_table,
            "Rows": len(source_frame),
            "Status": status,
            "Missing SQLite fields": ", ".join(missing),
        })
    report_frame = pd.DataFrame(report)
    if not report_frame.empty and (report_frame["Status"].astype(str).str.startswith("REVIEW")).any():
        # Keep the plan visible, but caller must stop before writing on missing columns.
        pass
    return plan, report_frame


def create_ims_workbook_snapshot_copy(
    payload: bytes,
    filename: str,
    sqlite_frames: dict[str, pd.DataFrame],
    workbook_tables: dict[str, WorkbookTable],
    selected_tables: Iterable[str] | None = None,
) -> tuple[bytes, str, pd.DataFrame]:
    """Replace selected business ListObjects from SQLite in a new macro-preserving copy."""
    from pathlib import Path
    from tempfile import TemporaryDirectory

    plan, report = prepare_sqlite_workbook_snapshot_plan(sqlite_frames, workbook_tables, selected_tables)
    if not plan:
        raise ValueError("No compatible business tables were selected for the workbook snapshot.")
    if not report.empty and report["Status"].astype(str).str.startswith("REVIEW").any():
        raise ValueError("The snapshot plan has missing database columns. Review the schema differences before writing.")
    try:
        import win32com.client  # type: ignore
    except ImportError as exc:
        raise RuntimeError("SQLite-to-XLSM snapshot export requires Windows, desktop Excel, and pywin32 installed in the DataBridge environment.") from exc

    suffix = ".xlsm" if filename.lower().endswith(".xlsm") else ".xlsx"
    output_name = f"{Path(filename).stem}_DataBridge_SQLiteSnapshot{suffix}"
    with TemporaryDirectory(prefix="ims_databridge_snapshot_") as temp_dir:
        input_path = Path(temp_dir) / f"source{suffix}"
        output_path = Path(temp_dir) / output_name
        input_path.write_bytes(payload)
        excel = None
        workbook = None
        try:
            excel = win32com.client.DispatchEx("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            excel.EnableEvents = False
            try:
                excel.AutomationSecurity = 3
                excel.AskToUpdateLinks = False
            except Exception:
                pass
            workbook = excel.Workbooks.Open(str(input_path), UpdateLinks=0, ReadOnly=False, AddToMru=False)
            for table_name, frame in plan.items():
                worksheet, list_object = _find_excel_list_object(workbook, table_name)
                if list_object is None:
                    raise ValueError(f"Named Excel table '{table_name}' was not found in the selected workbook.")
                headers = [str(list_object.ListColumns(i).Name) for i in range(1, list_object.ListColumns.Count + 1)]
                if headers != list(frame.columns):
                    raise ValueError(f"The live headers of '{table_name}' changed after inspection. Re-inspect the workbook before exporting.")
                body = list_object.DataBodyRange
                if body is not None:
                    body.ClearContents()
                header_row = int(list_object.HeaderRowRange.Row)
                first_col = int(list_object.Range.Column)
                column_count = int(list_object.ListColumns.Count)
                rows = len(frame)
                target_range = worksheet.Range(
                    worksheet.Cells(header_row, first_col),
                    worksheet.Cells(header_row + rows, first_col + column_count - 1),
                )
                list_object.Resize(target_range)
                if rows:
                    values = tuple(
                        tuple(_excel_value(value, protect_formulas=True) for value in row)
                        for row in frame.itertuples(index=False, name=None)
                    )
                    list_object.DataBodyRange.Value = values

            file_format = 52 if suffix == ".xlsm" else 51
            workbook.SaveAs(str(output_path), FileFormat=file_format, AddToMru=False)
            workbook.Close(SaveChanges=False)
            workbook = None
            result = output_path.read_bytes()
            verified = read_ims_workbook_tables(result, output_name)
            for table_name, expected_frame in plan.items():
                if table_name not in verified or len(verified[table_name].frame) != len(expected_frame):
                    raise RuntimeError(f"Post-save verification failed for '{table_name}'. The output is not being offered for download.")
                if list(verified[table_name].frame.columns) != list(expected_frame.columns):
                    raise RuntimeError(f"Post-save column verification failed for '{table_name}'.")
            # A macro-enabled source must remain macro-enabled after Excel saves the copy.
            if suffix == ".xlsm":
                with zipfile.ZipFile(BytesIO(payload)) as original_zip, zipfile.ZipFile(BytesIO(result)) as output_zip:
                    if "xl/vbaProject.bin" in original_zip.namelist() and "xl/vbaProject.bin" not in output_zip.namelist():
                        raise RuntimeError("The output copy did not preserve the source VBA project; it is not being offered for download.")
            return result, output_name, report
        finally:
            if workbook is not None:
                try:
                    workbook.Close(SaveChanges=False)
                except Exception:
                    pass
            if excel is not None:
                try:
                    excel.Quit()
                except Exception:
                    pass


def inspect_sql_columns(engine: Any, table_name: str, schema: str | None = None) -> pd.DataFrame:
    """Return SQL destination metadata as a displayable frame."""
    from sqlalchemy import inspect
    inspector = inspect(engine)
    if table_name not in inspector.get_table_names(schema=schema):
        raise ValueError("The selected destination table no longer exists.")
    return pd.DataFrame([
        {
            "Column": item.get("name"),
            "Type": str(item.get("type")),
            "Nullable": bool(item.get("nullable", True)),
            "Primary key": bool(item.get("primary_key", False)),
            "Generated": bool(item.get("computed") or item.get("identity") or item.get("autoincrement") is True),
            "Default": str(item.get("default")) if item.get("default") is not None else "",
        }
        for item in inspector.get_columns(table_name, schema=schema)
    ])


def append_to_sql_table(
    source: pd.DataFrame,
    engine: Any,
    table_name: str,
    mapping: dict[str, str],
    *,
    schema: str | None = None,
) -> int:
    """Append mapped master-data rows in one SQL transaction; never replace/drop."""
    from sqlalchemy import MetaData, Table, insert
    profile = identify_ims_table(table_name)
    if not profile or profile.write_policy != "master":
        raise ValueError(_write_policy_message(profile) if profile else "Unknown IMS destination table.")
    table = Table(table_name, MetaData(), schema=schema, autoload_with=engine)
    columns = {column.name for column in table.columns}
    safe_mapping = {src: dst for src, dst in mapping.items() if src in source.columns and dst in columns}
    if not safe_mapping:
        raise ValueError("No valid source-to-database column mappings remain.")
    if len(set(safe_mapping.values())) != len(safe_mapping):
        raise ValueError("Multiple source columns map to the same destination column.")
    pk_spec = MASTER_PRIMARY_KEYS.get(profile.entity)
    if pk_spec and pk_spec[0] in columns:
        pk_target = pk_spec[0]
        pk_source = next((src for src, dst in safe_mapping.items() if dst == pk_target), None)
        if pk_source is None:
            raise ValueError(f"The IMS primary-key column '{pk_target}' must be mapped or generated before writing.")
        if source[pk_source].map(_is_blank).any():
            raise ValueError(f"The IMS primary-key column '{pk_target}' contains blank values.")
    records = []
    for row in source.to_dict(orient="records"):
        record = {target: _excel_value(row.get(source_col)) for source_col, target in safe_mapping.items()}
        records.append(record)
    if not records:
        return 0
    with engine.begin() as connection:
        connection.execute(insert(table), records)
    return len(records)


def create_sqlite_copy(engine: Any, output_directory: str | None = None) -> tuple[Any, str, str]:
    """Create a consistent SQLite snapshot using sqlite3 backup, then return a new engine."""
    import sqlite3
    from datetime import datetime
    from pathlib import Path
    from sqlalchemy import create_engine

    if engine.dialect.name != "sqlite":
        raise ValueError("Automatic safe-copy creation is available only for local SQLite databases.")
    source_name = engine.url.database
    if not source_name or source_name == ":memory:":
        raise ValueError("An on-disk SQLite database file is required to create a safe copy.")
    source_path = Path(source_name).expanduser().resolve()
    if not source_path.exists():
        raise FileNotFoundError(f"SQLite database file does not exist: {source_path}")
    target_dir = Path(output_directory).expanduser().resolve() if output_directory else source_path.parent
    target_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    destination = target_dir / f"{source_path.stem}_DataBridge_{stamp}{source_path.suffix or '.db'}"
    source = sqlite3.connect(str(source_path), timeout=30)
    target = sqlite3.connect(str(destination), timeout=30)
    try:
        source.backup(target)
        target.commit()
    finally:
        target.close()
        source.close()
    copied_engine = create_engine(f"sqlite:///{destination.as_posix()}", future=True)
    return copied_engine, destination.name, str(destination)


def match_database_table(table_names: Iterable[str], desired_entity: str) -> str | None:
    """Pick only an exact known alias for an IMS entity; otherwise require user choice."""
    matches = []
    aliases = TABLE_ALIASES.get(desired_entity, set())
    alias_tokens = {_token(alias) for alias in aliases}
    for name in table_names:
        if _token(name) in alias_tokens:
            matches.append(str(name))
    return matches[0] if len(matches) == 1 else None
