IMS MODERN - PORTABLE RELEASE
=============================

HOW TO OPEN
1. Extract the COMPLETE ZIP folder to a normal local folder.
2. Double-click "Open IMS.vbs" for a quiet launch, or "Start IMS.cmd".
   You can also double-click IMS.Modern.exe directly.
3. Choose your Excel workbook or local SQLite database inside the app.
   A copy of the workbook you supplied is included in the Workbook folder.

NO .NET INSTALL REQUIRED
The published app is self-contained and carries its .NET runtime.
A complete portable release also contains the WebView2Runtime folder beside
IMS.Modern.exe. Do not move or delete that folder.

EXCEL MODE
Requires 64-bit Microsoft Excel desktop on that PC. The app controls Excel
through its Windows COM automation interface. Users without Excel can choose
SQLite mode instead.

SQLITE MODE
Does not require Excel or a database server. Each PC uses its own local .db
file. This is not multi-user network/server mode.

IMPORTANT
- Keep the whole folder together; do not open Frontend\index.html directly.
- Keep your database and backup files private.
- Test with a copy of your workbook before using important records.
- Fixed WebView2 runtime versions do not self-update. The app publisher must
  periodically rebuild and redistribute the package with a patched runtime.
- This is an integration candidate until Windows acceptance tests pass.
