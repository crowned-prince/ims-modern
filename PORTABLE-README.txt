IMS UNIFIED PORTABLE
====================

HOW TO OPEN
1. Extract the COMPLETE ZIP folder.
2. Double-click Open IMS.vbs (quiet) or Start IMS.cmd.
   You can also open IMS.Modern.exe directly.
3. Choose Excel workbook or local SQLite when prompted.
4. Sign in with the shared primary Admin account.

NO SEPARATE .NET / PYTHON / NODE INSTALLATION
The portable release is self-contained and includes the native .NET host,
Python-based DataBridge sidecar, and Microsoft WebView2 Fixed Version runtime.
Keep all subfolders beside IMS.Modern.exe. Do not run Frontend\index.html.

EXCEL MODE
Requires 64-bit Microsoft Excel desktop on that computer. The connector opens
the chosen workbook in a private hidden Excel process. Do not open/edit that
workbook in another Excel window while IMS is connected.

SQLITE MODE
Works without Excel. The database is a local single-computer file, not a
shared multi-PC SQL server. Excel and SQLite are distinct sources; no automatic
two-way synchronization is performed.

DATABRIDGE + AI
DataBridge runs inside IMS Modern as a local loopback sidecar and receives a
sanitized read-only snapshot of approved IMS business tables. AI analysis uses
local Ollama at 127.0.0.1:11434 and an installed model; Ollama/model files are
not included in the portable ZIP. AI results are suggestions; review the SQL
and results before making business decisions.

ADMIN ACCOUNT
The primary ADMIN credential is stored under the current Windows user's
%LOCALAPPDATA% identity profile. The same username/password works across the
Excel and SQLite sources connected by this Windows profile. Only a PBKDF2
verifier is mirrored to each connected database; plaintext is never copied.
Other staff/manager accounts remain source-specific. Disconnected sources
receive the current verifier the next time they connect. This is not a cloud
or cross-PC identity server.

SECURITY
Keep your workbook, SQLite files and backups private. Use Windows account
permissions and disk encryption. No app-local SQLite encryption is provided.

DataBridge startup diagnostics (rc4): if it fails to start, inspect the newest
%LOCALAPPDATA%\IMS Modern\Logs\DataBridge-startup-*.log file. Keep the entire
DataBridge folder (including its _internal subfolder) beside IMS.Modern.exe.
