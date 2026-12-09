# Security model and limitations

This document describes the protections present in this source release. It is not a security certification or penetration-test report.

## Implemented controls

- First-run admin creation; no hard-coded/default user password.
- New passwords are checked against length, repetition and common-password rules.
- Current password format: PBKDF2-HMAC-SHA256, 600,000 iterations, 16-byte random salt and 32-byte derived key; verification uses constant-time comparison.
- Existing 16-hex-character legacy hashes from the supplied VBA project can be verified and upgraded when a user signs in. The PBKDF2-SHA256 encoded format matches the supplied `modPasswordHash` VBA implementation.
- One primary Admin username/hash is kept in a local identity database under the current Windows user's `%LOCALAPPDATA%` profile and synchronized to the connected workbook/SQLite `Users` table. Only the PBKDF2 verifier is mirrored; plaintext passwords are not copied. This identity does not synchronize across separate Windows profiles or PCs. Other accounts are still source-specific.
- Failed sign-in throttle: five failed attempts per username triggers a five-minute lock. This throttle is in memory and resets when the application process exits; it is not a persistent distributed rate limiter.
- Idle session expires after 25 minutes.
- Role permissions are checked in the C# service layer before database actions. User password fields are never returned to the interface.
- WebView2 only loads the bundled local front end under the `https://ims.local` virtual host. Navigation from other origins is cancelled.
- A restrictive Content Security Policy blocks remote scripts, external connections, objects and form posts.
- WebView2 developer tools, browser context menus, password autosave and general autofill are disabled.
- The browser-to-host message bridge has a 1 MiB input cap and the backend accepts only explicit action names.
- Excel automation opens the workbook with `AutomationSecurity=ForceDisable`; the old workbook VBA project is not executed by the connector.
- DataBridge is started as a loopback-only sidecar and receives a one-session ticket plus a filtered JSON snapshot. It receives only allowlisted business tables/columns; it does not receive Users/passwords, Settings, AuditLog or customer/supplier contact fields, and it has no live connection handle to the active store.
- DataBridge AI restricts model-generated SQL to one read-only `SELECT`, checks table names and blocks known external/file/network functions; DuckDB external access is disabled for query execution. AI text explanations can still be wrong and must be reviewed.
- Excel workbook table/column schema is validated before enabling app actions. Each write batch creates a recoverable workbook checkpoint and attempts rollback if a write/save fails.
- SQLite writes are grouped in transactions; WAL, `synchronous=FULL`, foreign-key enforcement setting and busy timeout are configured.
- Product/user delete and transaction validation rules are enforced in the C# layer.

## Important limitations

- **Legacy VBA contains unsafe sample-account routines.** The original export includes a `CreateDefaultUsers` macro that seeds known example credentials and an emergency admin-reset routine. IMS Modern does not execute these macros, but do not run them on a live workbook. If connecting a workbook that has those accounts, reset their passwords or disable the accounts before operational use.

1. **No encryption at rest is provided for SQLite.** Passwords are hashed, but product, customer, supplier, sales and expense information is stored as ordinary SQLite data. A person who can read the database file can inspect it with a SQLite tool. Use separate Windows accounts with NTFS permissions, full-disk encryption (such as BitLocker where available), and protected backups.
2. **Backups are ordinary files.** Protect `Documents\IMS Backups` with Windows account permissions and device encryption. Do not email or upload database backups publicly.
3. **Local-only application.** There is no remote server, web login, cloud API, network listener or remote multi-user synchronization. Do not expose the local data file to multiple writers over a network share. A real multi-PC deployment needs a server database, authenticated API, TLS, server-side authorization, operational backups and concurrency testing.
4. **Excel mode requires 64-bit Excel and a single owner.** Do not open/edit the selected workbook in another Excel process while connected. The connector writes table rows from C# and does not call old VBA routines.
5. **The login throttle is process-local.** Restarting the app clears it. This is not equivalent to account lockout managed by a central identity provider.
6. **No code signing or automatic updater is included.** Obtain releases only from a trusted source and review source changes before rebuilding.
7. **No independent penetration test or Windows integration suite has been completed for this release.** Treat it as an RC until `docs/TEST-PLAN.md` has passed on a separate test machine with copied data.

## Safe deployment baseline

- Use a standard Windows user account; do not run the app as Administrator.
- Enable Windows device encryption/BitLocker where available.
- Set NTFS permissions so only intended Windows users can access the IMS data folder and backup folder.
- Use a strong unique password for each IMS account; disable accounts when staff leave.
- Keep at least one offline backup. Test a restore before relying on the backup process.
- For a multi-person/multi-PC business, do not improvise a shared SQLite file. Use a purpose-built server edition with a proper authentication/API layer.
- Never put customer-filled `IMS.xlsm`, SQLite databases, credentials or backups in a public Git repository.
