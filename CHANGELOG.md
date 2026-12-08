# Changelog

## v2.1.0 — 2026-12-08

### New

- **Change review.** Double-click a department file in «Склейка» (or right-click → «Переглянути зміни») to see every value the department changed as «було → стало»: row, sub-unit, name, field, old value, new value. The table has search and a field filter. Service fields (`update_date` etc.) are hidden by default. Selected rows can be copied with Ctrl+C.
- **Export to Excel.**
  - «Зміни в Excel…» saves the changes of all files into an `.xlsx` workbook with two sheets: a per-department summary and the full change list.
  - The review window exports the changes of a single file.
- **Corrected file after a merge:**
  - drop the corrected file into the list, and the older file of the same department is skipped automatically;
  - or use right-click → «Замінити на виправлений файл…»;
  - «Відкрити файли останньої склейки» restores the previous file list after the app was closed;
  - the merge offers to overwrite the previous result.
- **Automatic updates:**
  - on startup the app checks `https://soft.donetskstat.gov.ua/tpdss/update.json`;
  - if a newer version exists, the app installs it by itself and restarts;
  - «Перевірити оновлення» was added to the side menu.

### Improved

- The merge writes into a temporary file and replaces the result only after successful verification. A failed or cancelled merge no longer destroys the previous merged database.
- The app keeps working normally when the update server is down, times out (15 s), or returns an empty page instead of `update.json`. The downloaded installer must be a real executable with a matching SHA-256 before it runs.
- The release script finds Inno Setup 7.
- The developer's name is shown in «Довідка».

### Fixed

- The update check on startup never ran, because the window's `Loaded` event was not connected.

### Upgrade notes

- Version 2.0.0 cannot update itself: its update address was empty. Install 2.1.0 manually once with `TPDSSDataManagerSetup_2.1.0.exe`. Later versions will update automatically.
- The installer needs administrator rights (UAC), because the app is installed into Program Files.

### Requirements

- Windows x64 with the .NET 10 Desktop Runtime.
- Microsoft Access Database Engine x64 (DAO), from Microsoft Office with Access or from the Access Database Engine Redistributable.

### Files

| File | Purpose |
|---|---|
| `TPDSSDataManagerSetup_2.1.0.exe` | Installer (SHA-256 `F191DB83755BA0E906E0974CB739CF004FE539C7C20A53802ACA9C93034B4290`) |
| `update.json` | Update manifest for `https://soft.donetskstat.gov.ua/tpdss/` |

## v2.0.0

- Split and merge rewritten.
- New UI.
- Update checker.
