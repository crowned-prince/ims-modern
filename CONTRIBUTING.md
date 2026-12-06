# Contributing

Thanks for helping improve IMS Modern.

## Development rules

- Keep business logic, permissions and input validation in the C# service layer. Frontend hiding is a usability feature, not authorization.
- Keep all SQL statements parameterized. Do not build SQL from user-supplied values.
- Keep Excel table names and column maps synchronized with the supplied workbook and `ImsSchema.cs`.
- Preserve transaction boundaries for sales, purchases, stock movements and audit writes.
- Never log, export or return password hashes, secrets or authentication tokens.
- Preserve the `https://ims.local` WebView2 origin checks and the local-only Content Security Policy.
- Add acceptance tests for every new workflow and test both Excel and SQLite providers.
- Do not change the original workbook or VBA export silently. Explain schema or behavior changes in `CHANGELOG.md`.

## Pull request checklist

- [ ] Permission checks exist in the C# service layer.
- [ ] Inputs are validated on the C# side.
- [ ] Both data providers have been tested, or a clear reason is recorded for a provider-specific change.
- [ ] New report/dashboard values reconcile against a known test dataset.
- [ ] Backup and rollback behavior has been checked for the affected workflow.
- [ ] No credentials, real customer data or private workbook copies are committed.
