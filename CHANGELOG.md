# Changelog

## v2.2.0 — 2026-12-08

### New

- **«👁 Зміни» button.** Every file row in «Склейка» has a button that opens the «було → стало» review. Double-click and right-click → «Переглянути зміни» still work.
- **Split and merge by different people.** The person who merges no longer needs the PC where the split was done:
  - while no original database is chosen, the «1. Вихідна база» block is highlighted and explains what to pick;
  - «Склеїти» is never silently greyed out: pressing it without an original explains what is needed and opens the file dialog;
  - the original can simply be dropped in together with the department files. The app recognises it by its content (it holds all departments) and offers to use it as the original.
- **Wrong original database warning.** Every department file is compared with the chosen original: same `Ідентифікатор`, same ССП and СП.
  - A file whose rows mostly do not match is marked «Увага».
  - If most files do not match, the «1. Вихідна база» block turns red, and «Склеїти» asks for confirmation (default «Ні»).
  - The original's file date is shown next to its path.
- **First-run hint.** «Як склеїти — три кроки» at the top of «Склейка». «Зрозуміло, сховати» hides it for good.

### Improved

- **File names do not matter.** Department files can have any name or path, including `;`, apostrophes, brackets, long and network paths. Each file is copied under a simple temporary name before its tables are linked.
- **Archives:**
  - archives inside archives are unpacked (up to 3 levels);
  - Cyrillic names in zip files created by Windows Explorer are read correctly (system OEM code page);
  - temporary `~` files are skipped.
- **A full database is never merged as a department file.** A file with more than 3 departments (the original, a copy of it or an earlier merge result) is marked «Помилка».
- The main window opens maximised.

### Fixed

- **Old app icon after updating.** The installer now:
  - installs `logo.ico` and points the shortcuts at it;
  - refreshes the Windows icon cache;
  - creates the desktop shortcut by default.
- The window icon is set explicitly.

### Files

| File | Purpose |
|---|---|
| `TPDSSDataManagerSetup_2.2.0.exe` | Installer (SHA-256 `143B34DDA87D734528E8716C1DB7F7713A62BAF7472C384BC18D3CD74ABDCA70`) |
| `update.json` | Update manifest for `https://soft.donetskstat.gov.ua/tpdss/` |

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
