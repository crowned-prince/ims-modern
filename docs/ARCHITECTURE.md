# Architecture

## Runtime flow

```text
HTML / CSS / JavaScript (bundled local UI)
                 │ WebView2 postMessage
                 ▼
C# WinForms host (origin check, size cap, action routing)
                 │
                 ▼
ImsApplication (authentication, validation, roles, reports, audit)
                 │
          IImsStore abstraction
             /          \
            /            \
   ExcelComStore       SqliteStore
   64-bit Excel COM    Microsoft.Data.Sqlite
   xlsm ListObjects    local .db / .sqlite file
```

## Why the WebView2 host is a separate desktop window

The modern interface is hosted in a C# WinForms process. WebView2 is an official WinForms/WPF/Win32 integration, not a normal VBA UserForm control that can simply be embedded as an ordinary form widget. This project therefore uses a separate modern desktop shell while preserving the original workbook as a selectable data source.

## Excel connector behavior

- Starts a private hidden Excel COM automation instance.
- Disables VBA automation macros before opening the selected `.xlsm`.
- Opens the workbook for editing and validates all expected worksheet, ListObject and column names.
- Reads and writes the rows in the workbook's 13 tables.
- Saves every successful logical mutation batch.
- Creates a temporary pre-operation copy before each mutation batch; on an error it closes the workbook without saving, restores the checkpoint, reopens and revalidates. If rollback cannot be verified, it marks that store as faulted and tells the operator to stop and recover manually.
- Does not call or execute the source workbook's VBA macros. The C# application service reimplements the workflows it supports and persists into the original tables.

## SQLite connector behavior

- Creates a local SQL database file and matching tables from the schema catalog.
- Uses parameterized commands for data writes.
- Commits each logical mutation batch inside a SQLite transaction.
- Seeds categories, settings and the built-in Walk-in Customer during first initialization.
- Does not sync to Excel. Each file is an independent data source.

## Source schema mapping

The `ImsSchema` catalog lists every table and expected column in one place. The Excel connector uses it for schema validation and table access; the SQLite connector uses it to create and query tables. Keep it aligned with workbook changes. Do not rename/reorder an Excel table column and expect the connector to guess.

## Extension points

- Add a new data engine by implementing `IImsStore`.
- Add an operation in `ImsApplication.Handle`, validate it and enforce roles in C#.
- Add the matching UI action in the bundled `Frontend` files. UI visibility is for usability only; it does not replace C# authorization.
- Add schema/table changes to `ImsSchema` and test both connectors.
