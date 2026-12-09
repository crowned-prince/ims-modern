# Build information

- Component: IMS DataBridge 1.2.0 source, integrated into IMS Unified 1.1.0-rc4.
- Source compilation: passed in the preparation environment.
- Automated tests: 46 discovered; 42 passed; 4 AI SQL-safety tests skipped because `duckdb` and `sqlglot` were unavailable in the offline preparation environment.
- Sidecar startup: rc4 passes Streamlit settings through environment variables (not CLI flags), builds with redirectable standard streams while the parent hides the window, and logs process output to the IMS Modern local startup log folder.
- Package content: DataBridge application source, declared Python dependencies, sidecar build script, tests, generic IMS mapping profile and user documentation.
- Private source workbook, SQLite business database, credentials, setting values and row-level business data are excluded from the public source bundle.

## Environment limitations

The preparation environment did not provide Windows, .NET, desktop Excel, Excel COM, WebView2 or the optional AI SQL-analysis dependencies. The Streamlit AI route, read-only SQL safety suite, PyInstaller sidecar packaging, C# host compilation, WebView2 startup, Excel COM read/write and VBA form compilation therefore require Windows acceptance testing with the full declared dependencies. No claim of zero errors, successful native compilation or production certification is made.
