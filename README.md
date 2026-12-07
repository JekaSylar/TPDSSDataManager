# TPDSS Data Manager

A Windows desktop application (WPF, .NET 10) for the monthly ТП ДСС workflow of a regional statistics office. It splits the master Microsoft Access database (`pl_srv.accdb`) into one file per department, and then merges the filled-in files back into a database with the same structure as the original.

## Features

- **Split.** Reads the master database (it is opened read-only and never modified), shows the department tree with row counts, and creates `pl_srv_NN.accdb` for every checked department or sub-unit.
  - Departments that share a number get unique file names (`pl_srv_17.accdb`, `pl_srv_17_2.accdb`).
  - Each file can optionally be compacted and packed into `.zip` for e-mail.
- **Merge.** The result is a copy of the original database. Each department's rows are updated with the values from its file, matched on `Ідентифікатор`, and the multi-value field `Місяць відображення` is included. Table structure, lookups, queries and row order stay exactly as before the split. Rows of departments that did not send a file are kept unchanged.
- **Input checks before merging:**
  - accepts files, folders and zip / rar / 7z archives, by drag and drop or from a dialog;
  - detects the department by file content, not by file name;
  - flags wrong files, duplicated or outdated files (the newer file wins), deleted columns, deleted or new rows, and files with no changes;
  - shows which departments have not sent their file yet. The list can be copied to the clipboard.
- **Automatic verification.** After the merge, the result is compared value by value with the expected state, and a report `<result>_звіт.txt` is saved next to it. If verification fails or the operation is cancelled, the incomplete result is deleted.
- **Progress and cancellation.** Long operations show progress, elapsed time and a cancel button.
- **Over-the-air updates.** On startup the app can check `update.json` on your web hosting and offer to download and install the new version.

## Requirements

1. Windows x64 with the .NET 10 Desktop Runtime.
2. The Microsoft Access Database Engine (DAO), from either:
   - Microsoft Office with Access, or
   - the [Access Database Engine Redistributable](https://www.microsoft.com/en-us/download/details.aspx?id=54920), x64.

## Build

```
dotnet build TPDSSDataManager.slnx
dotnet run --project TPDSSDataManager.csproj
```

## Releasing an update

1. Increase `<Version>` in `TPDSSDataManager.csproj`. The app shows this version in its «Довідка» section.
2. Run the release script (requires [Inno Setup 6](https://jrsoftware.org/isinfo.php)):
   ```
   powershell -ExecutionPolicy Bypass -File tools\publish-update.ps1 -Notes "What's new"
   ```
   Add `-Mandatory` to force the update.
3. Upload both files from `installer\Output\` into one folder on the hosting:
   - `TPDSSDataManagerSetup_<version>.exe`
   - `update.json`
4. Set the address of `update.json`, either:
   - once in `AppInfo.DefaultUpdateUrl` before building, or
   - per computer, in the `UpdateUrl` field of `%AppData%\TPDSSDataManager\settings.json`.

`update.json` format:

```json
{
  "version": "2.1.0",
  "url": "TPDSSDataManagerSetup_2.1.0.exe",
  "sha256": "…",
  "notes": "What's new",
  "mandatory": false
}
```

`url` can be relative to `update.json` or absolute. The installer is checked against `sha256` before it runs.

## Project structure

| Path | Purpose |
|---|---|
| `MainWindow.xaml(.cs)` | UI: «Розбивка», «Склейка», «Довідка» |
| `Services/SplitService.cs` | Reads the department structure; splits the database |
| `Services/MergeService.cs` | Analyses input files; merges; verifies; writes the report |
| `Services/TableSnapshot.cs`, `Services/Dao.cs` | DAO helpers and in-memory table snapshots |
| `Services/InputFiles.cs` | Collects `.accdb` files from folders and archives |
| `Services/UpdateService.cs` | Update check, download and install |
| `installer/` | Inno Setup script |
| `tools/publish-update.ps1` | Builds the installer and `update.json` |
