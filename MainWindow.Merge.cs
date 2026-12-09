using System.Collections.ObjectModel;
using System.Diagnostics;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Threading;
using Microsoft.Win32;
using TPDSSDataManager.Models;
using TPDSSDataManager.Services;

namespace TPDSSDataManager
{
    public partial class MainWindow
    {
        // Склейка
        private string? _originalPath;
        private readonly ObservableCollection<PieceItem> _pieces = new();
        private AnalysisResult? _analysis;
        private CancellationTokenSource? _analysisCts;
        private MergeOutcome? _lastMerge;
        private bool _sessionRestored;

        // ================================================================ СКЛЕЙКА: ФАЙЛИ

        private void SetOriginal(string path, bool analyze)
        {
            _originalPath = path;
            _settings.OriginalPath = path;
            _analysis = null; // результат перевірки щодо попередньої бази вже не актуальний
            UpdateOriginalCard();
            UpdateCheckOriginalCard();
            if (analyze) _ = AfterOriginalChangedAsync();
            UpdateButtons();
        }

        /// <summary>Нова вихідна база: перевіряємо заново файли склейки, а потім файл на сторінці «Перевірка файлу».</summary>
        private async Task AfterOriginalChangedAsync()
        {
            await RunAnalysisAsync();
            if (_checkPiece != null && _checkedAgainst != _originalPath && NavCheck.IsChecked == true)
                await RunCheckAsync();
        }

        /// <summary>
        /// Блок «1. Вихідна база»: жовтий — базу не обрано, червоний — файли управлінь з нею не збігаються.
        /// </summary>
        private void UpdateOriginalCard()
        {
            string? path = _originalPath;
            string? mismatch = path != null ? _analysis?.OriginalMismatch : null;
            string? level = path == null ? "Warning" : mismatch != null ? "Danger" : null;

            TxtOriginalPath.Text = path == null
                ? "Не обрано. Натисніть «Обрати…» і вкажіть повну базу, яку розбивали (назва файлу може бути будь-якою). " +
                  "Або просто додайте її разом з файлами управлінь — програма розпізнає її сама."
                : $"{path}   ·   файл від {File.GetLastWriteTime(path):dd.MM.yyyy HH:mm}" + (mismatch != null ? "\n⚠ " + mismatch : "");
            TxtOriginalPath.Foreground = (System.Windows.Media.Brush)FindResource(level != null ? level + "Brush" : "MutedBrush");
            CardOriginal.Background = (System.Windows.Media.Brush)FindResource(level != null ? level + "SoftBrush" : "SurfaceBrush");
            CardOriginal.BorderBrush = (System.Windows.Media.Brush)FindResource(level != null ? level + "Brush" : "BorderBrush");
            BtnSelectOriginal.Style = (Style)FindResource(level != null ? "PrimaryButton" : "BaseButton");
        }

        private void BtnSelectOriginal_Click(object sender, RoutedEventArgs e) => SelectOriginal();

        private void BtnHideMergeHint_Click(object sender, RoutedEventArgs e)
        {
            MergeHint.Visibility = Visibility.Collapsed;
            _settings.MergeHintDismissed = true;
            _settings.Save();
        }

        private bool SelectOriginal()
        {
            var dlg = new OpenFileDialog { Filter = "База Access (*.accdb)|*.accdb", Title = "Оберіть вихідну базу (ту, яку розбивали)" };
            string? dir = _originalPath != null ? Path.GetDirectoryName(_originalPath) : _settings.PiecesDir;
            if (dir != null && Directory.Exists(dir)) dlg.InitialDirectory = dir;
            if (dlg.ShowDialog(this) != true) return false;

            // Якщо цей файл уже є в списку файлів управлінь — прибираємо його звідти
            var same = _pieces.FirstOrDefault(p => Path.GetFullPath(p.FilePath).Equals(Path.GetFullPath(dlg.FileName), StringComparison.OrdinalIgnoreCase));
            if (same != null) _pieces.Remove(same);
            RefreshPiecesView();
            SetOriginal(dlg.FileName, analyze: true);
            return true;
        }

        private async void BtnAddFiles_Click(object sender, RoutedEventArgs e)
        {
            var dlg = new OpenFileDialog
            {
                Multiselect = true,
                Title = "Файли від управлінь",
                Filter = "Бази та архіви (*.accdb;*.zip;*.rar;*.7z)|*.accdb;*.zip;*.rar;*.7z|Усі файли|*.*"
            };
            if (_settings.PiecesDir != null && Directory.Exists(_settings.PiecesDir)) dlg.InitialDirectory = _settings.PiecesDir;
            if (dlg.ShowDialog(this) != true) return;
            _settings.PiecesDir = Path.GetDirectoryName(dlg.FileNames[0]);
            await AddInputsAsync(dlg.FileNames);
        }

        private async void BtnAddFolder_Click(object sender, RoutedEventArgs e)
        {
            var dlg = new OpenFolderDialog { Title = "Папка з файлами від управлінь" };
            if (_settings.PiecesDir != null && Directory.Exists(_settings.PiecesDir)) dlg.InitialDirectory = _settings.PiecesDir;
            if (dlg.ShowDialog(this) != true) return;
            _settings.PiecesDir = dlg.FolderName;
            await AddInputsAsync(new[] { dlg.FolderName });
        }

        private void Merge_DragOver(object sender, DragEventArgs e)
        {
            e.Effects = !_busy && e.Data.GetDataPresent(DataFormats.FileDrop) ? DragDropEffects.Copy : DragDropEffects.None;
            e.Handled = true;
        }

        private async void Merge_Drop(object sender, DragEventArgs e)
        {
            if (_busy || !e.Data.GetDataPresent(DataFormats.FileDrop)) return;
            var paths = (string[])e.Data.GetData(DataFormats.FileDrop);

            // Якщо перетягнули один .accdb, а вихідну базу ще не обрано — все одно вважаємо його файлом управління
            await AddInputsAsync(paths);
        }

        private async Task AddInputsAsync(IEnumerable<string> paths, bool forceAnalysis = false)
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
                ShowError("Помилка додавання файлів", ex);
                return;
            }
            EndOperation("Готово");

            int added = 0;
            foreach (var f in found)
            {
                if (_pieces.Any(p => p.FilePath.Equals(f.Path, StringComparison.OrdinalIgnoreCase))) continue;
                _pieces.Add(new PieceItem { FilePath = f.Path, ArchiveName = f.ArchiveName, SourcePath = f.SourcePath });
                added++;
            }
            SortPieces();
            RefreshPiecesView();

            if (errors.Count > 0)
                MessageBox.Show(string.Join("\n", errors), "Деякі файли не додано", MessageBoxButton.OK, MessageBoxImage.Warning);
            else if (found.Count == 0)
                MessageBox.Show("Не знайдено файлів .accdb або архівів.", "Файли не знайдено", MessageBoxButton.OK, MessageBoxImage.Information);

            if (added > 0 || forceAnalysis) await RunAnalysisAsync();
        }

        private void SortPieces()
        {
            var sorted = _pieces.OrderBy(p => p.FileName, NaturalComparer.Instance).ToList();
            for (int i = 0; i < sorted.Count; i++)
            {
                int cur = _pieces.IndexOf(sorted[i]);
                if (cur != i) _pieces.Move(cur, i);
            }
        }

        private void RefreshPiecesView()
        {
            bool any = _pieces.Count > 0;
            GridPieces.Visibility = any ? Visibility.Visible : Visibility.Collapsed;
            DropHint.Visibility = any ? Visibility.Collapsed : Visibility.Visible;
            if (!any)
            {
                _analysis = null;
                _sessionRestored = false;
                UpdateOriginalCard();
                UpdateRestoreLink();
                ListCoverage.ItemsSource = null;
                BtnCopyMissing.Visibility = Visibility.Collapsed;
                TxtCoverage.Text = "Оберіть вихідну базу та додайте файли";
                TxtMergeSummary.Text = "3. Додайте файли — програма перевірить їх перед склейкою";
                TxtMergeSummary.Foreground = (System.Windows.Media.Brush)FindResource("TextBrush");
            }
            UpdateButtons();
        }

        private async void BtnClearFiles_Click(object sender, RoutedEventArgs e)
        {
            _pieces.Clear();
            MergeResultLinks.Visibility = Visibility.Collapsed;
            RefreshPiecesView();
            await Task.CompletedTask;
        }

        private async void GridPieces_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Delete) await RemoveSelectedPiecesAsync();
        }

        private async void MenuRemovePieces_Click(object sender, RoutedEventArgs e) => await RemoveSelectedPiecesAsync();

        private async Task RemoveSelectedPiecesAsync()
        {
            var selected = GridPieces.SelectedItems.Cast<PieceItem>().ToList();
            if (selected.Count == 0 || _busy) return;
            foreach (var p in selected) _pieces.Remove(p);
            RefreshPiecesView();
            if (_pieces.Count > 0) await RunAnalysisAsync();
        }

        private void MenuShowPiece_Click(object sender, RoutedEventArgs e)
        {
            if (GridPieces.SelectedItem is PieceItem p) OpenInExplorer(p.FilePath);
        }

        // ================================================================ СКЛЕЙКА: АНАЛІЗ

        private async Task RunAnalysisAsync()
        {
            if (_pieces.Count == 0) { RefreshPiecesView(); return; }

            _analysisCts?.Cancel();
            var cts = _analysisCts = new CancellationTokenSource();
            _analysis = null;
            foreach (var p in _pieces) if (p.Status == PieceStatus.Pending) p.Units = "аналіз...";
            TxtMergeSummary.Text = "Перевірка файлів...";
            TxtMergeSummary.Foreground = (System.Windows.Media.Brush)FindResource("TextBrush");

            BeginOperation("Перевірка файлів...", false);
            try
            {
                var result = await _mergeService.AnalyzeAsync(_originalPath, _pieces.ToList(), CreateProgress(), cts.Token);
                if (cts.IsCancellationRequested) return;
                ApplyAnalysis(result);
                EndOperation("Перевірку файлів завершено");
                OfferOriginalCandidate(result);
            }
            catch (OperationCanceledException)
            {
                EndOperation("Готово");
            }
            catch (Exception ex)
            {
                EndOperation("Помилка перевірки файлів");
                ShowError("Помилка перевірки", ex);
            }
        }

        private readonly HashSet<string> _declinedOriginals = new(StringComparer.OrdinalIgnoreCase);

        /// <summary>
        /// Вихідну базу не обрано, а серед доданих файлів є повна база (за вмістом, не за назвою) —
        /// пропонуємо використати її як вихідну.
        /// </summary>
        private void OfferOriginalCandidate(AnalysisResult result)
        {
            if (_originalPath != null || result.OriginalCandidate is not { } c || !_declinedOriginals.Add(c.FilePath)) return;
            var a = result.Pieces.First(p => p.Item == c);
            if (MessageBox.Show($"Файл «{c.DisplayName}» містить {a.UnitCount} підрозділів — схоже, це вихідна база (та, яку розбивали), " +
                                "а не файл управління.\n\nВикористати його як вихідну базу для склейки?",
                    "Знайдено вихідну базу", MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes)
                return;
            _pieces.Remove(c);
            RefreshPiecesView();
            SetOriginal(c.FilePath, analyze: true);
        }

        private void ApplyAnalysis(AnalysisResult result)
        {
            _analysis = result;
            UpdateOriginalCard();
            foreach (var a in result.Pieces)
            {
                var item = a.Item;
                item.IsIncluded = a.Include;
                item.Status = a.Status;
                item.Units = a.Units;
                item.RowsText = a.RowsText;
                item.ChangedText = a.ChangedText;
                item.Message = a.Message;
                item.Details = a.Details.Length > 0 ? a.Details : a.Message;
            }

            ListCoverage.ItemsSource = result.Coverage;
            BtnCopyMissing.Visibility = result.Coverage.Any(c => !c.IsComplete) ? Visibility.Visible : Visibility.Collapsed;
            int total = result.Coverage.Count(c => c.IsExpected);
            int complete = result.Coverage.Count(c => c.IsComplete && c.IsExpected);
            var missing = result.Coverage.Where(c => !c.IsComplete).ToList();
            TxtCoverage.Text = _originalPath == null
                ? "Оберіть вихідну базу, щоб побачити, хто ще не надіслав файл"
                : $"Отримано {complete} з {total}" + (missing.Count > 0 ? $", не вистачає: {missing.Count}" : " — усі на місці");

            int included = result.Pieces.Count(p => p.Include);
            int warnings = result.Pieces.Count(p => p.Include && p.Status == PieceStatus.Warning);
            int skipped = result.Pieces.Count - included;

            string summary;
            string brush = "TextBrush";
            if (_originalPath == null) { summary = "Файли перевірено. Щоб склеїти, оберіть вихідну базу (блок «1. Вихідна база» вгорі)"; brush = "WarningBrush"; }
            else if (result.OriginalMismatch != null) { summary = "⚠ Схоже, обрано не ту вихідну базу — див. блок «1. Вихідна база» вгорі"; brush = "DangerBrush"; }
            else if (included == 0) { summary = "Немає файлів для склейки"; brush = "DangerBrush"; }
            else
            {
                summary = $"До склейки: {included} файл(ів)";
                if (skipped > 0) summary += $", пропущено: {skipped}";
                if (warnings > 0) { summary += $", із зауваженнями: {warnings} (наведіть мишу на рядок)"; brush = "WarningBrush"; }
                if (missing.Count > 0) summary += $". Не надіслали: {missing.Count} (див. список праворуч)";
                summary += ". Що змінило управління — кнопка «Зміни» в рядку файлу";
            }
            TxtMergeSummary.Text = summary;
            TxtMergeSummary.Foreground = (System.Windows.Media.Brush)FindResource(brush);
            UpdateButtons();
        }
    }
}
