# TPDSS Data Manager

A Windows desktop application (WPF, .NET 10) for the monthly ТП ДСС workflow of a regional statistics office. It splits the master Microsoft Access database (`pl_srv.accdb`) into one file per department. It then merges the filled-in files back into a database with the same structure as the original.

## How it works

```
pl_srv.accdb ──Split──► pl_srv_01.accdb … pl_srv_20.accdb ──► departments fill them in
      │                                                            │
      └──────────────────────────Merge◄────────────────────────────┘
                     (copy of the original + each department's changes)
```

1. **Split.** Open the master database in «Розбивка», tick the departments and press «Розбити на файли». The app creates one `pl_srv_NN.accdb` per department. Keep the master database unchanged: the merge needs it.
2. **Fill in.** Each department fills in its own file and sends it back. Archives are fine, and the file does not have to be renamed.
3. **Check.** In «Склейка», drop the folder, files or archives into the window. Every file is analysed and marked OK, Увага (warning), Помилка (error) or Пропуск (skipped). Press «Зміни» (the eye button) in a file row to see exactly what the department changed.
4. **Merge.** Press «Склеїти». The result is verified automatically and a report is saved next to it.

## Features

- **Split.** Reads the master database, shows the department tree with row counts, and creates `pl_srv_NN.accdb` for every ticked department or sub-unit. The master is opened read-only and never modified.
  - Departments that share a number get unique file names (`pl_srv_17.accdb`, `pl_srv_17_2.accdb`).
  - Each file can optionally be compacted and packed into `.zip` for e-mail.
- **Merge.** The result is a copy of the original database. Each department's rows are updated with the values from its file, matched on `Ідентифікатор`. This includes the multi-value field `Місяць відображення`.
  - Table structure, lookups, queries and row order stay exactly as they were before the split.
  - Rows of departments that did not send a file are kept unchanged.
- **Input checks before merging:**
  - accepts files, folders and zip / rar / 7z archives, by drag and drop or from a dialog;
  - detects the department by file content, not by file name;
  - flags:
    - wrong files;
    - duplicated or outdated files (the newer file wins);
    - deleted columns, and deleted or new rows;
    - files with no changes;
  - shows which departments have not sent their file yet. The list can be copied to the clipboard.
- **Change review.** Press «Зміни» in a file row (double-click and right-click → «Переглянути зміни» also work) to open a «було → стало» table of every changed value: row, field, old value and new value. The table has search and a field filter. Service fields changed by the form itself (`update_date` etc.) are hidden by default.
- **Export to Excel.** «Зміни в Excel…» saves the changes of all files into an `.xlsx` workbook for management or control. It has two sheets: a per-department summary and the full change list, with filters and a frozen header. No Excel or extra libraries are needed to create it.
- **Corrected files after a merge.** If a department sends a corrected file after the merge:
  - drop it into the list, and the older file of the same department is skipped automatically. Alternatively, right-click the old file → «Замінити на виправлений файл…»;
  - if the app was closed in the meantime, «Відкрити файли останньої склейки» restores the previous file list;
  - the merge offers to overwrite the previous result. It merges into a temporary file and replaces the old result only after successful verification, so a failed or cancelled merge never destroys the previous database.
- **Automatic verification.** After the merge, the result is compared value by value with the expected state, and a report `<result>_звіт.txt` is saved next to it.
- **Progress and cancellation.** Long operations show progress, elapsed time and a cancel button.
- **Over-the-air updates.** See below.

## Over-the-air updates

On startup the app downloads `https://soft.donetskstat.gov.ua/tpdss/update.json`. If it describes a newer version, the app updates itself without asking:

1. it downloads the installer;
2. it checks the installer's SHA-256 checksum;
3. it closes, installs the update silently and starts the new version.

You can also check manually: use «Перевірити оновлення» at the bottom of the side menu or in «Довідка». In «Довідка» you can switch off the automatic update.

If the server is down, slow (15 s timeout), returns an empty page instead of the file, or the download is broken, the app writes a note in «Довідка» and keeps working as usual. The installer is started only if it is a real executable whose checksum matches.

The hosting is behind the Cloudflare proxy, and this works:

- a time-stamp query parameter is added to every `update.json` request, so a cached copy is never used;
- each installer has its own versioned file name.

Do not turn on «Under Attack» mode or a JS challenge for the `/tpdss/` path. Those pages block non-browser clients.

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

1. Increase `<Version>` in `TPDSSDataManager.csproj`, for example 2.1.0 → 2.2.0. This is the only place where the version is set.
2. Run the release script. It requires [Inno Setup](https://jrsoftware.org/isinfo.php) 7 or 6:
   ```
   powershell -ExecutionPolicy Bypass -File tools\publish-update.ps1 -Notes "What's new"
   ```
   Add `-Mandatory` to forbid declining the update during a manual check.
3. Upload both files from `installer\Output\` into the `/tpdss/` folder on the hosting. Upload the installer first, then `update.json`:
   - `TPDSSDataManagerSetup_<version>.exe`
   - `update.json` (replaces the previous one)
4. Check that `https://soft.donetskstat.gov.ua/tpdss/update.json` opens in a browser as JSON text.

The update address is set in `AppInfo.DefaultUpdateUrl`. It can be overridden per computer in the `UpdateUrl` field of `%AppData%\TPDSSDataManager\settings.json`.

`update.json` format:

```json
{
  "version": "2.1.0",
  "url": "TPDSSDataManagerSetup_2.1.0.exe",
  "sha256": "F191DB83755BA0E906E0974CB739CF004FE539C7C20A53802ACA9C93034B4290",
  "notes": "Що нового (shown during a manual check)",
  "mandatory": false
}
```

`url` can be relative to `update.json` or absolute.

## Project structure

| Path | Purpose |
|---|---|
| `MainWindow.xaml(.cs)` | UI: «Розбивка», «Склейка», «Довідка» |
| `ChangesWindow.xaml(.cs)` | «було → стало» change review window |
| `Services/SplitService.cs` | Reads the department structure; splits the database |
| `Services/MergeService.cs` | Analyses input files; builds the change list; merges; verifies; writes the report |
| `Services/TableSnapshot.cs`, `Services/Dao.cs` | DAO helpers and in-memory table snapshots |
| `Services/InputFiles.cs` | Collects `.accdb` files from folders and archives |
| `Services/ReviewData.cs`, `Services/ReviewExport.cs`, `Services/XlsxWriter.cs` | Change records and export to `.xlsx` |
| `Services/UpdateService.cs` | Update check, download and install |
| `installer/` | Inno Setup script |
| `tools/publish-update.ps1` | Builds the installer and `update.json` |
