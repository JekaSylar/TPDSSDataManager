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
    public partial class MainWindow : Window
    {
        private readonly AppSettings _settings = AppSettings.Load();
        private readonly SplitService _splitService = new();
        private readonly MergeService _mergeService = new();
        private readonly UpdateService _updates;

        // Розбивка
        private string? _sourcePath;
        private List<TreeNode> _nodes = new();
        private string? _lastSplitDir;

        // Склейка
        private string? _originalPath;
        private readonly ObservableCollection<PieceItem> _pieces = new();
        private AnalysisResult? _analysis;
        private CancellationTokenSource? _analysisCts;
        private MergeOutcome? _lastMerge;
        private bool _sessionRestored;

        // Довга операція
        private CancellationTokenSource? _operationCts;
        private readonly Stopwatch _operationTimer = new();
        private readonly DispatcherTimer _clock = new() { Interval = TimeSpan.FromMilliseconds(500) };
        private bool _busy;

        public MainWindow()
        {
            InitializeComponent();
            TxtVersion.Text = $"версія {AppInfo.VersionText}";
            TxtAboutProduct.Text = AppInfo.ProductName;
            TxtAboutVersion.Text = AppInfo.VersionText;
            TxtAboutDeveloper.Text = AppInfo.Developer;
            TxtAboutOrg.Text = AppInfo.Organization;
            GridPieces.ItemsSource = _pieces;
            ChkCompact.IsChecked = _settings.CompactPieces;
            ChkZip.IsChecked = _settings.ZipPieces;
            ChkAutoUpdate.IsChecked = _settings.CheckUpdatesOnStart;
            _updates = new UpdateService(_settings.EffectiveUpdateUrl);
            if (!_updates.IsConfigured) TxtUpdateStatus.Text = "Адресу сервера оновлень не налаштовано";
            _clock.Tick += (_, _) => UpdateProgressText();

            if (_settings.OriginalPath != null && File.Exists(_settings.OriginalPath))
                SetOriginal(_settings.OriginalPath, analyze: false);
            UpdateOriginalCard();
            MergeHint.Visibility = _settings.MergeHintDismissed ? Visibility.Collapsed : Visibility.Visible;

            UpdateRestoreLink();

            NavSplit.IsChecked = true;
        }

        // ================================================================ НАВІГАЦІЯ

        private void Nav_Checked(object sender, RoutedEventArgs e)
        {
            if (PageSplit == null) return;
            PageSplit.Visibility = NavSplit.IsChecked == true ? Visibility.Visible : Visibility.Collapsed;
            PageMerge.Visibility = NavMerge.IsChecked == true ? Visibility.Visible : Visibility.Collapsed;
            PageHelp.Visibility = NavHelp.IsChecked == true ? Visibility.Visible : Visibility.Collapsed;
        }

        // ================================================================ ПРОГРЕС / СТАН

        private void BeginOperation(string status, bool cancellable)
        {
            _busy = true;
            _operationCts = new CancellationTokenSource();
            TxtStatus.Text = status;
            MainProgress.Value = 0;
            ProgressPanel.Visibility = Visibility.Visible;
            BtnCancel.Visibility = cancellable ? Visibility.Visible : Visibility.Collapsed;
            BtnCancel.IsEnabled = true;
            _operationTimer.Restart();
            _clock.Start();
            UpdateProgressText();
            UpdateButtons();
        }

        private void EndOperation(string status)
        {
            _busy = false;
            _clock.Stop();
            _operationTimer.Stop();
            ProgressPanel.Visibility = Visibility.Collapsed;
            BtnCancel.Visibility = Visibility.Collapsed;
            TxtStatus.Text = status;
            _operationCts?.Dispose();
            _operationCts = null;
            UpdateButtons();
        }

        private IProgress<(double Percent, string Text)> CreateProgress() =>
            new Progress<(double Percent, string Text)>(p =>
            {
                MainProgress.Value = Math.Clamp(p.Percent, 0, 100);
                TxtStatus.Text = p.Text;
                UpdateProgressText();
            });

        private void UpdateProgressText()
        {
            var t = _operationTimer.Elapsed;
            TxtProgress.Text = $"{MainProgress.Value:0}%   {(int)t.TotalMinutes:00}:{t.Seconds:00}";
        }

        private void BtnCancel_Click(object sender, RoutedEventArgs e)
        {
            _operationCts?.Cancel();
            BtnCancel.IsEnabled = false;
            TxtStatus.Text = "Зупинка, зачекайте...";
        }

        private void UpdateButtons()
        {
            bool idle = !_busy;
            NavPanel.IsEnabled = idle;
            BtnSelectSource.IsEnabled = idle;
            BtnRunSplit.IsEnabled = idle && _sourcePath != null && SplitService.BuildTasks(_nodes).Count > 0;
            BtnSelectOriginal.IsEnabled = idle;
            BtnAddFiles.IsEnabled = idle;
            BtnAddFolder.IsEnabled = idle;
            BtnClearFiles.IsEnabled = idle && _pieces.Count > 0;
            GridPieces.IsEnabled = idle;
            PageMerge.AllowDrop = idle;
            // Без вихідної бази кнопка теж активна: натискання підкаже, що її треба обрати, і відкриє вибір файлу
            BtnRunMerge.IsEnabled = idle && _analysis != null && _analysis.CanMerge;
            BtnExportExcel.IsEnabled = idle && _analysis != null && _analysis.CanMerge;
            BtnRestoreSession.IsEnabled = idle;
            BtnSideUpdate.IsEnabled = idle;
        }

        private static void ShowError(string title, Exception ex) =>
            MessageBox.Show(ex.Message, title, MessageBoxButton.OK, MessageBoxImage.Error);

        private static void OpenInExplorer(string path)
        {
            try
            {
                if (File.Exists(path)) Process.Start("explorer.exe", $"/select,\"{path}\"");
                else if (Directory.Exists(path)) Process.Start("explorer.exe", $"\"{path}\"");
            }
            catch { }
        }

        private void Window_Closing(object? sender, System.ComponentModel.CancelEventArgs e)
        {
            if (_busy && MessageBox.Show("Операція ще виконується. Закрити програму?", "Увага",
                    MessageBoxButton.YesNo, MessageBoxImage.Warning) != MessageBoxResult.Yes)
            {
                e.Cancel = true;
                return;
            }
            _settings.CompactPieces = ChkCompact.IsChecked == true;
            _settings.ZipPieces = ChkZip.IsChecked == true;
            _settings.Save();
        }

        // ================================================================ РОЗБИВКА

        private async void BtnSelectSource_Click(object sender, RoutedEventArgs e)
        {
            var dlg = new OpenFileDialog { Filter = "База Access (*.accdb)|*.accdb", Title = "Оберіть вихідну базу" };
            if (_settings.OriginalPath != null) dlg.InitialDirectory = Path.GetDirectoryName(_settings.OriginalPath);
            if (dlg.ShowDialog(this) != true) return;

            _sourcePath = null;
            _nodes = new List<TreeNode>();
            TreeSSP.ItemsSource = null;
            SplitResultPanel.Visibility = Visibility.Collapsed;
            TxtSourcePath.Text = dlg.FileName;
            TxtSourceInfo.Text = "";

            BeginOperation("Читання структури бази...", false);
            try
            {
                var info = await _splitService.LoadStructureAsync(dlg.FileName);
                _sourcePath = dlg.FileName;
                _nodes = info.Nodes;
                foreach (var n in _nodes)
                {
                    n.PropertyChanged += (_, _) => UpdateSplitSelection();
                    foreach (var c in n.Children) c.PropertyChanged += (_, _) => UpdateSplitSelection();
                }
                TreeSSP.ItemsSource = _nodes;
                TreeSSP.Visibility = Visibility.Visible;
                TxtTreeEmpty.Visibility = Visibility.Collapsed;
                TxtSourceInfo.Text = $"Підрозділів: {_nodes.Count}\n" +
                    string.Join("\n", info.TableRows.Select(kv => $"[{kv.Key}]: {kv.Value} рядків"));
                UpdateSplitSelection();
                EndOperation("Структуру бази прочитано");
            }
            catch (Exception ex)
            {
                TreeSSP.Visibility = Visibility.Collapsed;
                TxtTreeEmpty.Visibility = Visibility.Visible;
                TxtSourcePath.Text = "Файл не обрано";
                EndOperation("Помилка читання бази");
                ShowError("Помилка", ex);
            }
        }

        private void UpdateSplitSelection()
        {
            var tasks = SplitService.BuildTasks(_nodes);
            TxtSplitSelection.Text = _sourcePath == null
                ? "Оберіть вихідну базу"
                : tasks.Count == 0 ? "Не відмічено жодного підрозділу" : $"Буде створено файлів: {tasks.Count}";
            UpdateButtons();
        }

        private void BtnCheckAll_Click(object sender, RoutedEventArgs e) { foreach (var n in _nodes) n.IsChecked = true; }
        private void BtnUncheckAll_Click(object sender, RoutedEventArgs e) { foreach (var n in _nodes) n.IsChecked = false; }

        private async void BtnRunSplit_Click(object sender, RoutedEventArgs e)
        {
            if (_sourcePath == null) return;
            var tasks = SplitService.BuildTasks(_nodes);
            if (tasks.Count == 0) return;

            var dlg = new OpenFolderDialog { Title = "Куди зберегти файли для управлінь?" };
            if (_settings.SplitOutputDir != null && Directory.Exists(_settings.SplitOutputDir)) dlg.InitialDirectory = _settings.SplitOutputDir;
            if (dlg.ShowDialog(this) != true) return;
            string outputDir = dlg.FolderName;

            var existing = tasks.Select(t => Path.Combine(outputDir, t.FileName)).Where(File.Exists).ToList();
            if (existing.Count > 0 && MessageBox.Show(
                    $"У папці вже є файли ({existing.Count} шт.), наприклад {Path.GetFileName(existing[0])}. Перезаписати?",
                    "Перезапис файлів", MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes)
                return;

            _settings.SplitOutputDir = outputDir;
            _settings.CompactPieces = ChkCompact.IsChecked == true;
            _settings.ZipPieces = ChkZip.IsChecked == true;
            SplitResultPanel.Visibility = Visibility.Collapsed;
            BeginOperation("Розбивка...", true);
            try
            {
                var created = await _splitService.SplitAsync(_sourcePath, outputDir, tasks, ChkCompact.IsChecked == true, ChkZip.IsChecked == true,
                    CreateProgress(), _operationCts!.Token);

                // Запам'ятовуємо вихідну базу — вона знадобиться для склейки
                _settings.OriginalPath = _sourcePath;
                _settings.Save();
                SetOriginal(_sourcePath, analyze: _pieces.Count > 0);

                _lastSplitDir = outputDir;
                TxtSplitResult.Text = $"Створено файлів: {created.Count}. Вихідну базу збережіть без змін — вона потрібна для склейки.";
                SplitResultPanel.Visibility = Visibility.Visible;
                EndOperation($"✓ Розбивку завершено: {created.Count} файлів");
            }
            catch (OperationCanceledException)
            {
                EndOperation("Розбивку скасовано");
            }
            catch (Exception ex)
            {
                EndOperation("Помилка розбивки");
                ShowError("Помилка розбивки", ex);
            }
        }

        private void BtnOpenSplitFolder_Click(object sender, RoutedEventArgs e)
        {
            if (_lastSplitDir != null) OpenInExplorer(_lastSplitDir);
        }

        // ================================================================ СКЛЕЙКА: ФАЙЛИ

        private void SetOriginal(string path, bool analyze)
        {
            _originalPath = path;
            _settings.OriginalPath = path;
            _analysis = null; // результат перевірки щодо попередньої бази вже не актуальний
            UpdateOriginalCard();
            if (analyze) _ = RunAnalysisAsync();
            UpdateButtons();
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

        // ================================================================ СКЛЕЙКА: ПЕРЕГЛЯД ЗМІН

        private static T? FindParent<T>(DependencyObject? d) where T : DependencyObject
        {
            while (d != null && d is not T)
                d = d is System.Windows.Media.Visual or System.Windows.Media.Media3D.Visual3D
                    ? System.Windows.Media.VisualTreeHelper.GetParent(d)
                    : LogicalTreeHelper.GetParent(d);
            return d as T;
        }

        private async void GridPieces_MouseDoubleClick(object sender, MouseButtonEventArgs e)
        {
            var source = e.OriginalSource as DependencyObject;
            if (FindParent<CheckBox>(source) != null) return;
            if (FindParent<DataGridRow>(source) is { Item: PieceItem p }) await OpenReviewAsync(p);
        }

        private async void BtnReviewPiece_Click(object sender, RoutedEventArgs e)
        {
            if (sender is FrameworkElement { DataContext: PieceItem p }) await OpenReviewAsync(p);
        }

        private async void MenuReviewPiece_Click(object sender, RoutedEventArgs e)
        {
            if (GridPieces.SelectedItem is PieceItem p) await OpenReviewAsync(p);
        }

        private async Task OpenReviewAsync(PieceItem p)
        {
            if (_busy) return;
            if (p.Status is PieceStatus.Pending or PieceStatus.Error)
            {
                MessageBox.Show(p.Status == PieceStatus.Error ? p.Message : "Зачекайте завершення перевірки файлів.",
                    p.FileName, MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            BeginOperation($"Підготовка переліку змін {p.FileName}...", false);
            ReviewResult review;
            try
            {
                review = await _mergeService.ReviewAsync(_originalPath, new[] { p }, CancellationToken.None);
                EndOperation("Готово");
            }
            catch (Exception ex)
            {
                EndOperation("Помилка");
                ShowError("Не вдалося прочитати зміни", ex);
                return;
            }

            string subtitle = p.Units + (p.ArchiveName != null ? $"  ·  з архіву {p.ArchiveName}" : "") +
                              (_originalPath == null ? "  ·  вихідну базу не обрано, тому зміни визначити неможливо" : "");
            var win = new ChangesWindow(review, $"Файл {p.FileName}", subtitle,
                $"Зміни_{Path.GetFileNameWithoutExtension(p.FileName)}_{DateTime.Now:yyyy-MM-dd}.xlsx")
            {
                Owner = this,
                InitialDirectory = _settings.ResultDir ?? _settings.PiecesDir
            };
            win.ShowDialog();
        }

        private async void BtnExportExcel_Click(object sender, RoutedEventArgs e)
        {
            if (_analysis == null || !_analysis.CanMerge) return;
            var included = _pieces.Where(p => p.IsIncluded).ToList();

            var dlg = new SaveFileDialog
            {
                Filter = "Книга Excel (*.xlsx)|*.xlsx",
                FileName = $"ТП ДСС_зміни_{DateTime.Now:yyyy-MM-dd}.xlsx",
                Title = "Куди зберегти зміни?"
            };
            string? dir = _settings.ResultDir ?? _settings.PiecesDir;
            if (dir != null && Directory.Exists(dir)) dlg.InitialDirectory = dir;
            if (dlg.ShowDialog(this) != true) return;

            BeginOperation("Підготовка книги Excel...", false);
            try
            {
                var review = await _mergeService.ReviewAsync(_originalPath, included, CancellationToken.None);
                await Task.Run(() => ReviewExport.Save(dlg.FileName, review, includeSummary: true));
                EndOperation($"✓ Збережено {Path.GetFileName(dlg.FileName)}: змін {review.Changes.Count}");
                Process.Start(new ProcessStartInfo(dlg.FileName) { UseShellExecute = true });
            }
            catch (Exception ex)
            {
                EndOperation("Помилка вивантаження");
                ShowError("Не вдалося зберегти книгу Excel", ex);
            }
        }

        // ================================================================ СКЛЕЙКА: ВИПРАВЛЕНИЙ ФАЙЛ / ОСТАННЯ СКЛЕЙКА

        private async void MenuReplacePiece_Click(object sender, RoutedEventArgs e)
        {
            if (_busy || GridPieces.SelectedItem is not PieceItem old) return;
            var dlg = new OpenFileDialog
            {
                Title = $"Виправлений файл замість {old.FileName}",
                Filter = "Бази та архіви (*.accdb;*.zip;*.rar;*.7z)|*.accdb;*.zip;*.rar;*.7z|Усі файли|*.*"
            };
            string? dir = _settings.PiecesDir ?? Path.GetDirectoryName(old.SourcePath);
            if (dir != null && Directory.Exists(dir)) dlg.InitialDirectory = dir;
            if (dlg.ShowDialog(this) != true) return;

            _pieces.Remove(old);
            await AddInputsAsync(new[] { dlg.FileName }, forceAnalysis: true);
        }

        private void UpdateRestoreLink()
        {
            var sources = _settings.LastMergeSources.Where(File.Exists).ToList();
            if (sources.Count == 0 || _pieces.Count > 0)
            {
                BtnRestoreSession.Visibility = Visibility.Collapsed;
                return;
            }
            string when = _settings.LastMergeTime is { } t ? $" від {t:dd.MM.yyyy HH:mm}" : "";
            BtnRestoreSession.Content = $"↺  Відкрити файли останньої склейки{when} ({sources.Count} шт.)";
            BtnRestoreSession.Visibility = Visibility.Visible;
        }

        private async void BtnRestoreSession_Click(object sender, RoutedEventArgs e)
        {
            var sources = _settings.LastMergeSources.Where(File.Exists).ToList();
            int lost = _settings.LastMergeSources.Count - sources.Count;
            if (sources.Count == 0) return;
            _sessionRestored = true;
            await AddInputsAsync(sources);
            if (lost > 0)
                MessageBox.Show($"Не знайдено файлів з останньої склейки: {lost}. Можливо, їх перемістили чи видалили.",
                    "Остання склейка", MessageBoxButton.OK, MessageBoxImage.Warning);
            else
                TxtStatus.Text = "Файли останньої склейки відкрито. Додайте виправлений файл — старий файл того ж управління буде пропущено автоматично.";
        }

        private async void PieceCheck_Click(object sender, RoutedEventArgs e)
        {
            if (sender is CheckBox { DataContext: PieceItem item })
            {
                item.IsIncluded = ((CheckBox)sender).IsChecked == true;
                await RunAnalysisAsync();
            }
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
            int total = result.Coverage.Count(c => !c.IsUnassigned);
            int complete = result.Coverage.Count(c => c.IsComplete && !c.IsUnassigned);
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

        // ================================================================ СКЛЕЙКА: ЗАПУСК

        private async void BtnRunMerge_Click(object sender, RoutedEventArgs e)
        {
            if (_analysis == null || !_analysis.CanMerge) return;
            if (_originalPath == null)
            {
                // Розбивати й склеювати може різна людина на різних ПК — тоді вихідна база тут ще не відома
                MessageBox.Show("Для склейки потрібна вихідна база — повна база, яку розбивали на файли для управлінь " +
                                "(її надсилає той, хто робив розбивку; назва файлу може бути будь-якою).\n\n" +
                                "Зараз відкриється вікно вибору файлу. Після вибору програма перевірить файли, і можна буде склеїти.",
                    "Оберіть вихідну базу", MessageBoxButton.OK, MessageBoxImage.Information);
                SelectOriginal();
                return;
            }
            if (_analysis.OriginalMismatch != null &&
                MessageBox.Show(_analysis.OriginalMismatch + "\n\nЯкщо склеїти з нею, рядки управлінь, які не надіслали файл, довідники та інші таблиці " +
                                "буде взято з цієї (іншої) версії бази.\n\nВсе одно склеїти?",
                    "Не та вихідна база?", MessageBoxButton.YesNo, MessageBoxImage.Warning, MessageBoxResult.No) != MessageBoxResult.Yes)
                return;
            var included = _pieces.Where(p => p.IsIncluded).ToList();

            var missing = _analysis.Coverage.Where(c => c.IsMissing).ToList();
            if (missing.Count > 0)
            {
                string list = string.Join("\n", missing.Take(15).Select(m => "• " + m.Ssp));
                if (missing.Count > 15) list += $"\n… та ще {missing.Count - 15}";
                if (MessageBox.Show($"Ще не надіслали файли:\n\n{list}\n\nЇхні рядки залишаться такими, як у вихідній базі. Продовжити склейку?",
                        "Не всі управління надіслали файли", MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes)
                    return;
            }

            var dlg = new SaveFileDialog
            {
                Filter = "База Access (*.accdb)|*.accdb",
                FileName = $"pl_srv_склеєна_{DateTime.Now:yyyy-MM-dd}.accdb",
                Title = "Куди зберегти склеєну базу?"
            };
            string? dir = _settings.ResultDir ?? _settings.PiecesDir;
            // Повторна склейка (виправлений файл) — пропонуємо замінити попередній результат
            string? previous = _lastMerge?.ResultPath ?? (_sessionRestored ? _settings.LastResultPath : null);
            if (previous != null && Directory.Exists(Path.GetDirectoryName(previous)))
            {
                dir = Path.GetDirectoryName(previous);
                dlg.FileName = Path.GetFileName(previous);
                dlg.Title = "Куди зберегти склеєну базу? (можна замінити попередню)";
            }
            if (dir != null && Directory.Exists(dir)) dlg.InitialDirectory = dir;
            if (dlg.ShowDialog(this) != true) return;

            if (Path.GetFullPath(dlg.FileName).Equals(Path.GetFullPath(_originalPath), StringComparison.OrdinalIgnoreCase))
            {
                MessageBox.Show("Не можна зберігати результат поверх вихідної бази. Оберіть інше ім'я.", "Увага", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }
            if (included.Any(p => Path.GetFullPath(p.FilePath).Equals(Path.GetFullPath(dlg.FileName), StringComparison.OrdinalIgnoreCase)))
            {
                MessageBox.Show("Не можна зберігати результат поверх файлу управління. Оберіть інше ім'я.", "Увага", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }
            _settings.ResultDir = Path.GetDirectoryName(dlg.FileName);
            _settings.Save();

            MergeResultLinks.Visibility = Visibility.Collapsed;
            BeginOperation("Склейка...", true);
            try
            {
                _lastMerge = await _mergeService.MergeAsync(_originalPath, included, dlg.FileName, CreateProgress(), _operationCts!.Token);
                var m = _lastMerge;

                _settings.LastMergeSources = included.Select(p => p.SourcePath).Where(s => s.Length > 0)
                    .Distinct(StringComparer.OrdinalIgnoreCase).ToList();
                _settings.LastResultPath = m.ResultPath;
                _settings.LastMergeTime = DateTime.Now;
                _settings.Save();
                string time = $"{(int)m.Duration.TotalMinutes}:{m.Duration.Seconds:00}";
                if (m.Verified)
                {
                    TxtMergeSummary.Text = $"✓ Склейку завершено за {time}. Перевірка пройдена: оновлено {m.UpdatedRows} рядків" +
                                           (m.NewRows > 0 ? $", додано {m.NewRows}" : "") + ", розбіжностей немає.";
                    TxtMergeSummary.Foreground = (System.Windows.Media.Brush)FindResource("SuccessBrush");
                    EndOperation("✓ Склейку завершено, перевірка пройдена");
                }
                else
                {
                    TxtMergeSummary.Text = $"⚠ Склейку завершено за {time}, але перевірка знайшла розбіжностей: {m.Mismatches}. Дивіться звіт.";
                    TxtMergeSummary.Foreground = (System.Windows.Media.Brush)FindResource("DangerBrush");
                    EndOperation("⚠ Склейку завершено з розбіжностями");
                }
                MergeResultLinks.Visibility = Visibility.Visible;
            }
            catch (OperationCanceledException)
            {
                EndOperation("Склейку скасовано, незавершений файл видалено");
            }
            catch (Exception ex)
            {
                EndOperation("Помилка склейки");
                ShowError("Помилка склейки", ex);
            }
        }

        private void BtnOpenResultFolder_Click(object sender, RoutedEventArgs e)
        {
            if (_lastMerge != null) OpenInExplorer(_lastMerge.ResultPath);
        }

        private void BtnOpenReport_Click(object sender, RoutedEventArgs e)
        {
            if (_lastMerge?.ReportPath is { Length: > 0 } path && File.Exists(path))
                Process.Start(new ProcessStartInfo(path) { UseShellExecute = true });
        }

        private void BtnCopyMissing_Click(object sender, RoutedEventArgs e)
        {
            if (_analysis == null) return;
            var missing = _analysis.Coverage.Where(c => !c.IsComplete).ToList();
            if (missing.Count == 0) return;
            string text = "Ще не надіслали заповнені файли ТП ДСС:\n" +
                          string.Join("\n", missing.Select(m => "• " + m.Ssp + (m.IsMissing ? "" : $" (отримано {m.CoveredRows} з {m.TotalRows} рядків)")));
            try
            {
                Clipboard.SetText(text);
                TxtStatus.Text = $"Список скопійовано ({missing.Count}) — можна вставити в лист чи месенджер";
            }
            catch (Exception ex) { ShowError("Не вдалося скопіювати", ex); }
        }

        // ================================================================ ОНОВЛЕННЯ

        private UpdateManifest? _pendingUpdate;

        private async void Window_Loaded(object sender, RoutedEventArgs e)
        {
            UpdateSideUpdateButton();
            if (_settings.CheckUpdatesOnStart && _updates.IsConfigured)
                await CheckForUpdatesAsync(auto: true);
        }

        private async void BtnCheckUpdates_Click(object sender, RoutedEventArgs e)
        {
            if (_busy) return;
            if (!_updates.IsConfigured)
            {
                MessageBox.Show("Адресу сервера оновлень не налаштовано.\n\n" +
                                $"Вкажіть посилання на update.json у полі «UpdateUrl» файлу:\n{AppSettings.SettingsFilePath}",
                    "Оновлення", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            // Оновлення вже знайдено під час запуску, але тоді програма була зайнята — встановлюємо одразу
            if (_pendingUpdate != null) await InstallUpdateAsync(_pendingUpdate, auto: false);
            else await CheckForUpdatesAsync(auto: false);
        }

        private void ChkAutoUpdate_Click(object sender, RoutedEventArgs e)
        {
            _settings.CheckUpdatesOnStart = ChkAutoUpdate.IsChecked == true;
            _settings.Save();
        }

        private void UpdateSideUpdateButton()
        {
            BtnSideUpdate.Content = _pendingUpdate != null ? $"⬆ Оновити до версії {_pendingUpdate.Version}" : "Перевірити оновлення";
            BtnSideUpdate.Foreground = _pendingUpdate != null
                ? (System.Windows.Media.Brush)FindResource("WarningSoftBrush")
                : new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(0x94, 0xA3, 0xB8));
            BtnSideUpdate.Visibility = _updates.IsConfigured ? Visibility.Visible : Visibility.Collapsed;
        }

        /// <param name="auto">
        /// true — перевірка під час запуску: нову версію встановлюємо без запитань, а якщо сервер не відповідає,
        /// мовчки працюємо далі. false — користувач натиснув «Перевірити оновлення».
        /// </param>
        private async Task CheckForUpdatesAsync(bool auto)
        {
            BtnCheckUpdates.IsEnabled = false;
            BtnSideUpdate.IsEnabled = false;
            BtnSideUpdate.Content = "Перевірка оновлень...";
            TxtUpdateStatus.Text = "Перевірка...";
            try
            {
                var manifest = await _updates.CheckAsync();
                if (manifest == null)
                {
                    _pendingUpdate = null;
                    TxtUpdateStatus.Text = $"Встановлено актуальну версію ({AppInfo.VersionText}). Перевірено {DateTime.Now:dd.MM.yyyy HH:mm}";
                    if (!auto) MessageBox.Show($"У вас остання версія програми ({AppInfo.VersionText}).", "Оновлення", MessageBoxButton.OK, MessageBoxImage.Information);
                    return;
                }

                _pendingUpdate = manifest;
                TxtUpdateStatus.Text = $"Доступна нова версія {manifest.Version}";
                if (auto)
                {
                    // Поки йшла перевірка, користувач міг уже почати роботу — тоді не заважаємо,
                    // а пропонуємо оновитися кнопкою в боковому меню.
                    if (_busy) return;
                    await InstallUpdateAsync(manifest, auto: true);
                    return;
                }

                string notes = string.IsNullOrWhiteSpace(manifest.Notes) ? "" : $"\n\nЩо нового:\n{manifest.Notes.Trim()}";
                if (MessageBox.Show($"Доступна нова версія {manifest.Version} (у вас {AppInfo.VersionText}).{notes}\n\n" +
                                    "Оновити зараз? Програма закриється і через кілька секунд відкриється вже нова версія.",
                        "Оновлення програми", MessageBoxButton.YesNo, MessageBoxImage.Question) == MessageBoxResult.Yes)
                    await InstallUpdateAsync(manifest, auto: false);
            }
            catch (Exception ex)
            {
                // Сервер недоступний, файлу ще немає тощо — програма просто працює далі
                TxtUpdateStatus.Text = $"Не вдалося перевірити оновлення ({ex.Message}). Програма працює як звичайно.";
                if (!auto)
                    MessageBox.Show($"Не вдалося перевірити оновлення: {ex.Message}.\n\nПрограма працює як звичайно, спробуйте пізніше.",
                        "Оновлення", MessageBoxButton.OK, ex is UpdateUnavailableException ? MessageBoxImage.Information : MessageBoxImage.Warning);
            }
            finally
            {
                BtnCheckUpdates.IsEnabled = true;
                BtnSideUpdate.IsEnabled = !_busy;
                UpdateSideUpdateButton();
            }
        }

        private async Task InstallUpdateAsync(UpdateManifest manifest, bool auto)
        {
            if (_busy)
            {
                if (!auto) MessageBox.Show("Зачекайте завершення поточної операції та повторіть оновлення.", "Оновлення");
                return;
            }
            BeginOperation($"Оновлення до версії {manifest.Version}: завантаження...", true);
            string installer;
            try
            {
                installer = await _updates.DownloadAsync(manifest, CreateProgress(), _operationCts!.Token);
            }
            catch (OperationCanceledException)
            {
                EndOperation("Оновлення скасовано");
                UpdateSideUpdateButton();
                return;
            }
            catch (Exception ex)
            {
                EndOperation("Не вдалося завантажити оновлення — програма працює далі");
                TxtUpdateStatus.Text = "Не вдалося завантажити оновлення: " + ex.Message;
                if (!auto) ShowError("Оновлення", ex);
                UpdateSideUpdateButton();
                return;
            }
            EndOperation($"Встановлення версії {manifest.Version}...");

            try
            {
                UpdateService.RunInstaller(installer);
            }
            catch (Exception ex)
            {
                // Наприклад, користувач відмовився в запиті прав адміністратора (UAC)
                TxtStatus.Text = "Оновлення не встановлено — програма працює далі";
                TxtUpdateStatus.Text = "Оновлення не встановлено: " + ex.Message;
                if (!auto) ShowError("Не вдалося запустити встановлення", ex);
                UpdateSideUpdateButton();
                return;
            }
            _settings.Save();
            _busy = false;
            Application.Current.Shutdown();
        }
    }

    /// <summary>Природне сортування імен файлів: pl_srv_9 перед pl_srv_10.</summary>
    internal sealed class NaturalComparer : IComparer<string>
    {
        public static readonly NaturalComparer Instance = new();

        public int Compare(string? x, string? y)
        {
            x ??= ""; y ??= "";
            int i = 0, j = 0;
            while (i < x.Length && j < y.Length)
            {
                if (char.IsDigit(x[i]) && char.IsDigit(y[j]))
                {
                    int si = i, sj = j;
                    while (i < x.Length && char.IsDigit(x[i])) i++;
                    while (j < y.Length && char.IsDigit(y[j])) j++;
                    int c = long.Parse(x[si..i]).CompareTo(long.Parse(y[sj..j]));
                    if (c != 0) return c;
                }
                else
                {
                    int c = char.ToLowerInvariant(x[i]).CompareTo(char.ToLowerInvariant(y[j]));
                    if (c != 0) return c;
                    i++; j++;
                }
            }
            return (x.Length - i).CompareTo(y.Length - j);
        }
    }
}
