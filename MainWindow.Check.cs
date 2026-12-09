using System.Windows;
using System.Windows.Controls;
using Microsoft.Win32;
using TPDSSDataManager.Models;
using TPDSSDataManager.Services;

namespace TPDSSDataManager
{
    public partial class MainWindow
    {
        // ================================================================ ПЕРЕВІРКА ОДНОГО ФАЙЛУ

        /// <summary>Файл, який зараз перевіряється на сторінці «Перевірка файлу».</summary>
        private PieceItem? _checkPiece;
        /// <summary>Шлях до вихідної бази, з якою зроблено останню перевірку (щоб повторити її після зміни бази).</summary>
        private string? _checkedAgainst;
        private bool _checkFilesUpdating;

        private void UpdateCheckOriginalCard()
        {
            string? path = _originalPath;
            TxtCheckOriginal.Text = path == null
                ? "Не обрано. Без неї програма не знає, що було до заповнення, тож зміни показати неможливо."
                : $"{path}   ·   файл від {File.GetLastWriteTime(path):dd.MM.yyyy HH:mm}";
            TxtCheckOriginal.Foreground = (System.Windows.Media.Brush)FindResource(path == null ? "WarningBrush" : "MutedBrush");
            CardCheckOriginal.Background = (System.Windows.Media.Brush)FindResource(path == null ? "WarningSoftBrush" : "SurfaceBrush");
            CardCheckOriginal.BorderBrush = (System.Windows.Media.Brush)FindResource(path == null ? "WarningBrush" : "BorderBrush");
            BtnCheckOriginal.Style = (Style)FindResource(path == null ? "PrimaryButton" : "BaseButton");
        }

        private void BtnCheckOriginal_Click(object sender, RoutedEventArgs e)
        {
            if (_busy) return;
            SelectOriginal();
        }

        private async void BtnCheckPick_Click(object sender, RoutedEventArgs e)
        {
            if (_busy) return;
            var dlg = new OpenFileDialog
            {
                Title = "Файл від управління",
                Filter = "Бази та архіви (*.accdb;*.zip;*.rar;*.7z)|*.accdb;*.zip;*.rar;*.7z|Усі файли|*.*"
            };
            if (_settings.PiecesDir != null && Directory.Exists(_settings.PiecesDir)) dlg.InitialDirectory = _settings.PiecesDir;
            if (dlg.ShowDialog(this) != true) return;
            _settings.PiecesDir = Path.GetDirectoryName(dlg.FileName);
            await OpenCheckInputsAsync(new[] { dlg.FileName });
        }

        private void Check_DragOver(object sender, DragEventArgs e)
        {
            e.Effects = !_busy && e.Data.GetDataPresent(DataFormats.FileDrop) ? DragDropEffects.Copy : DragDropEffects.None;
            e.Handled = true;
        }

        private async void Check_Drop(object sender, DragEventArgs e)
        {
            if (_busy || !e.Data.GetDataPresent(DataFormats.FileDrop)) return;
            await OpenCheckInputsAsync((string[])e.Data.GetData(DataFormats.FileDrop));
        }

        private async Task OpenCheckInputsAsync(IEnumerable<string> paths)
        {
            BeginOperation("Пошук файлів та розпакування архівів...", false);
            List<InputFiles.Found> found;
            List<string> errors;
            try
            {
                (found, errors) = await InputFiles.CollectAsync(paths);
            }
            catch (Exception ex)
            {
                EndOperation("Помилка");
                ShowError("Не вдалося відкрити файл", ex);
                return;
            }
            EndOperation("Готово");

            if (found.Count == 0)
            {
                MessageBox.Show(errors.Count > 0 ? string.Join("\n", errors) : "Не знайдено файлів .accdb або архівів.",
                    "Файл не знайдено", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            var items = found.Select(f => new PieceItem { FilePath = f.Path, ArchiveName = f.ArchiveName, SourcePath = f.SourcePath })
                .OrderBy(p => p.FileName, NaturalComparer.Instance).ToList();
            _checkFilesUpdating = true;
            CmbCheckFiles.ItemsSource = items;
            CmbCheckFiles.SelectedIndex = 0;
            CmbCheckFiles.Visibility = items.Count > 1 ? Visibility.Visible : Visibility.Collapsed;
            _checkFilesUpdating = false;
            if (items.Count > 1)
                TxtStatus.Text = $"Знайдено файлів: {items.Count}. Перевіряється перший — інший можна обрати у списку вгорі.";

            await RunCheckAsync(items[0]);
        }

        private async void CmbCheckFiles_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (_checkFilesUpdating || _busy || CmbCheckFiles.SelectedItem is not PieceItem p || p == _checkPiece) return;
            await RunCheckAsync(p);
        }

        /// <summary>Перевіряє файл (або повторює перевірку поточного, якщо змінилась вихідна база).</summary>
        private async Task RunCheckAsync(PieceItem? piece = null)
        {
            piece ??= _checkPiece;
            if (piece == null || _busy) return;
            _checkPiece = piece;
            _checkedAgainst = _originalPath;
            TxtCheckFile.Text = piece.FilePath + (piece.ArchiveName != null ? $"   ·   з архіву {piece.ArchiveName}" : "");

            BeginOperation($"Перевірка {piece.FileName}...", false);
            FileCheckResult result;
            try
            {
                result = await _mergeService.CheckFileAsync(_originalPath, piece, CreateProgress(), CancellationToken.None);
                EndOperation($"Перевірено {piece.FileName}");
            }
            catch (Exception ex)
            {
                EndOperation("Помилка перевірки");
                ShowError("Не вдалося перевірити файл", ex);
                return;
            }

            // Перетягнули повну базу, а вихідну ще не обрано — найпевніше, це вона і є
            if (result.IsOriginalCandidate &&
                MessageBox.Show($"Файл «{piece.DisplayName}» містить {result.Analysis.UnitCount} підрозділів — схоже, це вихідна база " +
                                "(та, яку розбивали), а не файл управління.\n\nВикористати його як вихідну базу?",
                    "Знайдено вихідну базу", MessageBoxButton.YesNo, MessageBoxImage.Question) == MessageBoxResult.Yes)
            {
                ClearCheck();
                SetOriginal(piece.FilePath, analyze: true);
                TxtStatus.Text = "Вихідну базу обрано. Тепер перетягніть файл від управління.";
                return;
            }

            ShowCheckResult(piece, result);
            var a = result.Analysis;
            string verdict = a.Status switch
            {
                PieceStatus.Error => "файл не підходить",
                PieceStatus.Warning => "є зауваження",
                _ => result.HasOriginal ? "у порядку" : "вихідну базу не обрано"
            };
            AppLog.Write(a.Status == PieceStatus.Error ? LogLevel.Warning : LogLevel.Info, "Перевірка файлу",
                $"{piece.FileName}" + (a.Units is { Length: > 0 } u && u != "—" ? $" ({u})" : "") + $": {verdict}" + (result.HasOriginal && a.TotalRows > 0 ? $", змінено {result.ChangedRows} з {result.TotalRows} рядків" : ""),
                $"Файл: {piece.FilePath}" + (piece.ArchiveName != null ? $" (з архіву {piece.ArchiveName})" : "") +
                $"\nВихідна база: {_originalPath ?? "не обрано"}" +
                (a.Problems.Count > 0 ? "\nЗауваження:\n" + string.Join("\n", a.Problems.Select(p => "  • " + p)) : ""));
        }

        private void ClearCheck()
        {
            _checkPiece = null;
            _checkedAgainst = null;
            CmbCheckFiles.ItemsSource = null;
            CmbCheckFiles.Visibility = Visibility.Collapsed;
            TxtCheckFile.Text = "Перетягніть файл .accdb або архів у вікно, чи натисніть «Обрати файл…»";
            CheckDropZone.Visibility = Visibility.Visible;
            CheckChanges.Visibility = Visibility.Collapsed;
            CheckSummary.Visibility = Visibility.Collapsed;
            TxtCheckEmpty.Visibility = Visibility.Visible;
            BtnCheckToMerge.Visibility = Visibility.Collapsed;
        }

        private void ShowCheckResult(PieceItem piece, FileCheckResult r)
        {
            var a = r.Analysis;
            bool readable = a.TotalRows > 0;

            // Ліворуч — зміни «було → стало»
            CheckDropZone.Visibility = readable ? Visibility.Collapsed : Visibility.Visible;
            CheckChanges.Visibility = readable ? Visibility.Visible : Visibility.Collapsed;
            CheckChanges.InitialDirectory = _settings.ResultDir ?? _settings.PiecesDir;
            CheckChanges.Show(r.Review, $"Зміни_{Path.GetFileNameWithoutExtension(piece.FileName)}_{DateTime.Now:yyyy-MM-dd}.xlsx",
                !r.HasOriginal ? "Оберіть вихідну базу (блок угорі ліворуч), щоб побачити зміни"
                : "Змін не виявлено — схоже, управління надіслало незаповнений файл");

            // Праворуч — висновок
            TxtCheckEmpty.Visibility = Visibility.Collapsed;
            CheckSummary.Visibility = Visibility.Visible;
            CheckSummary.ScrollToTop();

            (string text, string fg, string bg) = a.Status switch
            {
                PieceStatus.Error => ("✕  Файл не підходить", "DangerBrush", "DangerSoftBrush"),
                PieceStatus.Warning => ("!  Є зауваження", "WarningBrush", "WarningSoftBrush"),
                _ when !r.HasOriginal => ("?  Не з чим порівняти", "WarningBrush", "WarningSoftBrush"),
                _ => ("✓  Файл у порядку", "SuccessBrush", "SuccessSoftBrush")
            };
            TxtCheckPill.Text = text;
            TxtCheckPill.Foreground = (System.Windows.Media.Brush)FindResource(fg);
            CheckPill.Background = (System.Windows.Media.Brush)FindResource(bg);

            TxtCheckUnits.Text = a.Units.Length > 0 && a.Units != "—" ? a.Units : piece.FileName;
            TxtCheckMeta.Text = $"{piece.FileName} · файл від {piece.FileTime:dd.MM.yyyy HH:mm}" +
                                (piece.ArchiveName != null ? $" · з архіву {piece.ArchiveName}" : "");

            CheckTiles.Visibility = readable ? Visibility.Visible : Visibility.Collapsed;
            TxtTileRows.Text = r.TotalRows.ToString();
            TxtTileChanged.Text = r.HasOriginal ? r.ChangedRows.ToString() : "?";
            TxtTileForeign.Text = r.HasOriginal ? r.ForeignEdits.ToString() : "?";
            TxtTileForeign.Foreground = (System.Windows.Media.Brush)FindResource(r.ForeignEdits > 0 ? "WarningBrush" : "TextBrush");
            TileForeign.Background = (System.Windows.Media.Brush)FindResource(r.ForeignEdits > 0 ? "WarningSoftBrush" : "BgBrush");

            var problems = a.Problems.ToList();
            if (!r.HasOriginal) problems.Insert(0, "Вихідну базу не обрано — програма не знає, що було до заповнення, тому змін не видно");
            if (r.AddedRows > 0 && problems.All(p => !p.Contains("нових рядків"))) problems.Add($"Нових рядків: {r.AddedRows}");
            ListCheckProblems.ItemsSource = problems;
            TxtCheckOk.Visibility = problems.Count == 0 && r.HasOriginal ? Visibility.Visible : Visibility.Collapsed;

            ListCheckFields.ItemsSource = r.ByField;
            CheckByFieldPanel.Visibility = r.ByField.Count > 0 ? Visibility.Visible : Visibility.Collapsed;
            ListCheckSp.ItemsSource = r.BySp;
            CheckBySpPanel.Visibility = r.BySp.Count > 0 && r.HasOriginal ? Visibility.Visible : Visibility.Collapsed;

            BtnCheckToMerge.Visibility = a.Status != PieceStatus.Error ? Visibility.Visible : Visibility.Collapsed;
            UpdateButtons();
        }

        private void CheckField_Click(object sender, RoutedEventArgs e)
        {
            if (sender is FrameworkElement { Tag: string field }) CheckChanges.FilterByField(field);
        }

        /// <summary>Переносить перевірений файл до списку склейки.</summary>
        private async void BtnCheckToMerge_Click(object sender, RoutedEventArgs e)
        {
            if (_busy || _checkPiece == null) return;
            var p = _checkPiece;
            bool already = _pieces.Any(x => x.FilePath.Equals(p.FilePath, StringComparison.OrdinalIgnoreCase));
            NavMerge.IsChecked = true;
            if (already)
            {
                TxtStatus.Text = $"{p.FileName} уже є у списку склейки";
                return;
            }
            _pieces.Add(new PieceItem { FilePath = p.FilePath, ArchiveName = p.ArchiveName, SourcePath = p.SourcePath });
            SortPieces();
            RefreshPiecesView();
            await RunAnalysisAsync();
        }
    }
}
