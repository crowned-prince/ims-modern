# Security model and deployment limits

## Included safeguards

- New passwords are hashed with PBKDF2-HMAC-SHA256 using 600,000 iterations, random 16-byte salts and 32-byte derived keys.
- The application can verify the 16-hex legacy password hash used by the supplied VBA project; after a successful login, it replaces that legacy hash with the PBKDF2 format.
- User passwords are never returned by the table-list API or displayed in the user table.
- Roles are enforced in C# service methods, not only by hiding navigation items.
- Login throttling is 5 failed attempts followed by a 5-minute lockout per username in the running process. Sessions expire after 25 minutes of inactivity.
- WebView2 loads local packaged content through the fixed `https://ims.local` virtual host. Messages must originate from that host and are size-limited. DevTools, default context menus, browser autofill and password autosave are disabled.
- The page has a restrictive Content Security Policy and no network `connect-src` permission.
- Excel automation opens the selected workbook with macro execution forced off. It validates table/column layout before editing. Each logical edit batch saves a temporary checkpoint; on an error it attempts to restore the workbook before allowing another action.
- SQLite mutations run inside transactions; database backups use SQLite's backup API.
- CSV export protects text beginning with formula-triggering characters.

## Important limits — read before real use

1. **SQLite is not encrypted at rest in this build.** The app password gates application access but does not encrypt the `.db` file. A person with access to the Windows account and file can copy or edit it. Restrict the database folder with Windows permissions and enable BitLocker/device encryption. Do not store the database in a shared folder.
2. **The Excel workbook is also a file.** The application login does not prevent someone with filesystem access from copying or editing the `.xlsm`. Protect the Windows account and the workbook location. The workbook's VBA code is not a secure access boundary.
3. **No server-side identity service or network access control exists.** SQLite mode is intended for one PC. Do not treat a file share as a multi-user SQL server.
4. **No MFA, remote login, SSO, account recovery service or password reset email exists.** Keep a safe offline backup and manage account recovery through a controlled administrator process.
5. **The lockout counter is process-local.** Restarting the application clears in-memory failed-attempt counts. Do not describe this as an enterprise authentication gateway.
6. **Excel COM is a Windows desktop automation dependency.** Use 64-bit Excel, keep the workbook in a trusted local folder and close other edit sessions for that file. Test all writes on a duplicate workbook.
7. **Backup is not disaster recovery by itself.** Copy backups to a separate, access-controlled device/location using your organisation's normal backup process. Periodically test restore from a copy.
8. **This source candidate has not passed a Windows security review or production acceptance test.** Do not store high-value or regulated records until an independent review and all acceptance tests are complete.

## Safe first test

- Make at least two copies of `Original/IMS.xlsm`; keep one untouched.
- Use the second copy for all Excel-mode testing.
- Start SQLite mode with a throwaway `.db` file for independent testing.
- Create test accounts and fictional data only.
- Test each role with separate logins; verify the service refuses actions even when a user crafts a UI message.
- Test backup and restore before relying on either data source.
