# Publish the new source to GitHub safely

The project is intended to be source-reviewable. Before publishing, remember that the `Original/` workbook and `OriginalVBA/` export are supplied files and are deliberately ignored by Git by default.

## Create a public repository

1. Create an empty repository on GitHub. Do not upload any populated business workbook, database or backup.
2. Open PowerShell in the extracted `IMS_Modern_Source` folder.
3. Check Git's ignore rules:

   ```powershell
   git check-ignore -v .\Original\IMS.xlsm .\OriginalVBA\IMS_VBA_Export.zip .\OriginalVBA\IMS_VBA_Export\modUsers.bas
   ```

   All three paths should be reported as ignored. If any path is not ignored, stop and fix `.gitignore` before staging.
4. Initialize and commit the new source:

   ```powershell
   git init
   git add .
   git status --short
   ```

5. Inspect `git status --short` carefully. The two legacy files should not appear in the staged changes. Also check that no `.db`, `.sqlite`, exported CSV, backup, password or private shop data is being staged.
6. Commit and connect the repository URL copied from GitHub:

   ```powershell
   git commit -m "Initial IMS Modern source release"
   git branch -M main
   git remote add origin https://github.com/YOUR-ACCOUNT/YOUR-REPOSITORY.git
   git push -u origin main
   ```

Replace the example repository URL with the URL GitHub gives you. Never put a password or personal access token directly in a command or source file.

## Before every update

Run `git status --short`, inspect changed files, and confirm no customer data, database, backup, `IMS.xlsm` or legacy export is included. The root MIT license applies to new IMS Modern files only; the supplied legacy workbook and VBA export are not covered by that license.
