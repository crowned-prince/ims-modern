# IMS Modern schema compatibility audit

This document describes the structural checks and mapping rules used by the IMS DataBridge integration. It intentionally does not publish business-record counts, account names, contact details, password verifiers, settings, audit descriptions or any other private values from a user's workbook or SQLite database.

## Structural checks

When a user selects workbook and SQLite copies, DataBridge inspects the selected files at runtime. It checks named Excel tables, worksheet/table headers, SQLite table metadata, data types, nullability and available primary/foreign-key information. It does not assume that a future user's file has the same headers or column order as the schema profile.

The supplied IMS Modern mapping profile documents the standard table pairing, including the workbook's `tblStockMovements` name and the SQLite `Inventory` name. SQLite installations may also contain a generated `AuditId` primary key that has no direct workbook counterpart. Such generated or store-specific fields must be handled by the destination's metadata and must not be guessed from column position.

## Relationship and integrity checks

SQLite's declared foreign-key constraints may be absent or incomplete in an IMS-compatible database. The integration therefore performs explicit checks for the master-data references it can identify, such as product/category/supplier and transaction/detail relationships. These checks are useful validation, not proof that every legacy VBA or application rule is represented.

DataBridge creates a separate output copy for supported transfer workflows. It does not overwrite the selected source workbook or SQLite database. The current integrated desktop workflow gives DataBridge a sanitized read-only snapshot; it does not expose the live IMS database connection, password hashes, Settings or AuditLog rows to the AI workspace.

## Safe migration boundary

DataBridge is intentionally limited to safe master-data preparation for Products, Categories, Suppliers and Customers. Generic bulk writes to Users, Settings, AuditLog, Sales, SaleDetails, Purchases, PurchaseDetails, StockMovements/Inventory and Expenses remain blocked where writing around the IMS application could bypass account controls, invoices, totals, stock movement and audit logic.

The active IMS transaction service uses either the selected Excel workbook or selected SQLite database at a time. There is no automatic two-way synchronization. Any migration should use backups, preflight validation and a separate output copy, followed by a Windows acceptance test in IMS Modern.

## Test and deployment limitations

The source has static and Python regression checks, but the native C# app, WebView2 runtime, Excel COM writer and VBA patches still require compilation and execution on Windows with the declared build dependencies. The DataBridge AI route also requires local Ollama, an installed model, DuckDB and SQLGlot. AI output can be incorrect and must be checked against source data.
