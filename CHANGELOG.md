# Changelog

## v2.4.0 — 2026-12-09

### New

- **«Перевірка файлу» page** (right after «Склейка»). Drop one department file (or an archive) to see what it changed, without merging anything:
  - the «було → стало» table with search, field filter and Excel export (the same table as in the review window);
  - a verdict («Файл у порядку» / «Є зауваження» / «Файл не підходить») with the analysis notes;
  - tiles: rows in the file, changed rows, rows with edits in fields departments do not fill;
  - changed rows per field (click a field to filter the table) and per СП;
  - «Додати до склейки» puts the checked file into the merge list.
  - The original database is shared with «Склейка»; choosing another one re-runs the check. A dropped full database is offered as the original.
- **Update window.** The app no longer closes without warning:
  - at start-up a window shows the new version, its notes and a 20-second countdown, with «Оновити зараз» and «Пізніше» (no «Пізніше» for a mandatory update). If the user has already opened something, there is no countdown;
  - the download progress is shown in the same window, then «програма закриється через 4 с… і відкриється знову»;
  - errors (server unavailable, no installer) stay in the window, and the app keeps working;
  - a postponed update is offered by the sidebar button and on «Довідка».
- **«Програму оновлено до версії …»** window on the first start of a new version, with the notes from `assets\whatsnew.txt`.
- **«Журнал» page** (between «Перевірка файлу» and «Довідка»): a log of what the app did and of every error.
  - Entries: split, merge (with numbers, files and report path), single-file checks, Excel exports, updates, cancellations, and all errors including unexpected ones (with technical details).
  - Filter (all / errors and warnings / errors only), search, and a details pane for the selected entry.
  - «Копіювати» (selected entries, or all shown, with the app and Windows versions on top), Ctrl+C, «Зберегти у файл…», «Очистити».
  - The sidebar shows «⚠ нових помилок: N» until the page is opened.
  - Stored in `%AppData%\TPDSSDataManager\journal.jsonl`. Only the last 1000 entries are kept (the file is rewritten when it passes 1200 lines); long details are cut at 8000 characters.
  - `TPDSS_Errors.txt` is no longer written next to the results. Error messages say the details are in «Журнал».

### Improved

- **«Довідка» uses the whole width:** a four-step strip and instructions on the left; about, updates, «Що нового» and status (Access Database Engine, original database, folders) on the right.
- The installer starts the updated app as the normal user (`runasoriginaluser`), so drag and drop from Explorer works right after an update.
- `tools\publish-update.ps1` takes the update notes from `assets\whatsnew.txt` when `-Notes` is not given.
- The changes table is a shared control (`ChangesView`).

## v2.3.0 — 2026-12-08

### New

- **Protection from accidental edits.** Departments fill in only four fields: `Контроль виконання`, `Примітки`, `Відповідальна особа` and `Місяць відображення` (checked on all real files). The merge now carries only these fields, plus the «змінено» marks (`update_date`, `Змінено`, `Ким змінено`), into existing rows.
  - If a department changed any other field (`Найменування ПС`, `Назва ССП`, dates, codes…), the file is marked «Увага» with the list of fields, and the value from the original database is kept.
  - The review window highlights such changes and adds a «Примітка» column. A filter «Лише «чужі» поля» shows only them. The Excel export has the same column.
  - The merge report shows how many such changes were not carried over.
  - The checkbox «Переносити лише поля, які заповнюють управління» on «Склейка» turns the protection off. Turning it off asks for confirmation; the choice is remembered.
  - New rows are still added in full.
- **Warning when a database is open in Access.** Before a split, and before a merge, the app checks whether the original database or a department file is open in Access. A copy of a database that is being edited may be incomplete. The app offers to close Access and check again, to continue anyway, or to go back. A stale `.laccdb` left after a crash does not trigger the warning.
- **Typo in «Назва ССП» in the original database is recognised.** A ССП with a few rows whose СП belongs to another department (for example «17. Департамент управління персоналом» with СП «20. Головний спеціаліст з питань захисту інформації») is shown with an explanation:
  - on «Розбивка» it is unchecked, because no department needs such a file;
  - on «Склейка» it is not counted as «не надіслали»; the note gives the row's `Ідентифікатор`;
  - the merge report marks it as a typo in the original database.
- **Self-test for releases.** `tools\selftest.ps1` builds the app and runs it with `--selftest`. It splits the real original database, merges the unchanged pieces (the result must equal the original), merges the real filled files with protection on and off, and verifies everything. Nothing in `test_db` is changed.

### Improved

- **Spaces are trimmed.** Leading and trailing spaces in `Контроль виконання`, `Примітки` and `Відповідальна особа` are removed in the rows a department sent. A value of spaces only becomes empty.
- The code of the main window is split into files by page: `MainWindow.Split.cs`, `MainWindow.Merge.cs`, `MainWindow.MergeReview.cs`, `MainWindow.MergeRun.cs`, `MainWindow.Updates.cs`.

### Files

| File | Purpose |
|---|---|
| `TPDSSDataManagerSetup_2.3.0.exe` | Installer (SHA-256 `83521AC62575B8A89CD888AB3495DB3C15D0851BFD769E1B55976853738CDDCC`) |
| `update.json` | Update manifest for `https://soft.donetskstat.gov.ua/tpdss/` |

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
