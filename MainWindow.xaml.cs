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
            BtnRunMerge.IsEnabled = idle && _originalPath != null && _analysis != null && _analysis.CanMerge;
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
            TxtOriginalPath.Text = path;
            _settings.OriginalPath = path;
            if (analyze) _ = RunAnalysisAsync();
            UpdateButtons();
        }

        private void BtnSelectOriginal_Click(object sender, RoutedEventArgs e)
        {
            var dlg = new OpenFileDialog { Filter = "База Access (*.accdb)|*.accdb", Title = "Оберіть вихідну базу (ту, яку розбивали)" };
            if (_originalPath != null) dlg.InitialDirectory = Path.GetDirectoryName(_originalPath);
            if (dlg.ShowDialog(this) != true) return;
            SetOriginal(dlg.FileName, analyze: true);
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

        private async Task AddInputsAsync(IEnumerable<string> paths)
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
                _pieces.Add(new PieceItem { FilePath = f.Path, ArchiveName = f.ArchiveName });
                added++;
            }
            SortPieces();
            RefreshPiecesView();

            if (errors.Count > 0)
                MessageBox.Show(string.Join("\n", errors), "Деякі файли не додано", MessageBoxButton.OK, MessageBoxImage.Warning);
            else if (found.Count == 0)
                MessageBox.Show("Не знайдено файлів .accdb або архівів.", "Файли не знайдено", MessageBoxButton.OK, MessageBoxImage.Information);

            if (added > 0) await RunAnalysisAsync();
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

        private void ApplyAnalysis(AnalysisResult result)
        {
            _analysis = result;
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
            if (_originalPath == null) { summary = "Оберіть вихідну базу (ту, яку розбивали)"; brush = "WarningBrush"; }
            else if (included == 0) { summary = "Немає файлів для склейки"; brush = "DangerBrush"; }
            else
            {
                summary = $"До склейки: {included} файл(ів)";
                if (skipped > 0) summary += $", пропущено: {skipped}";
                if (warnings > 0) { summary += $", із зауваженнями: {warnings} (наведіть мишу на рядок)"; brush = "WarningBrush"; }
                if (missing.Count > 0) summary += $". Не надіслали: {missing.Count} (див. список праворуч)";
            }
            TxtMergeSummary.Text = summary;
            TxtMergeSummary.Foreground = (System.Windows.Media.Brush)FindResource(brush);
            UpdateButtons();
        }

        // ================================================================ СКЛЕЙКА: ЗАПУСК

        private async void BtnRunMerge_Click(object sender, RoutedEventArgs e)
        {
            if (_originalPath == null || _analysis == null || !_analysis.CanMerge) return;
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

        private async void Window_Loaded(object sender, RoutedEventArgs e)
        {
            if (_settings.CheckUpdatesOnStart && _updates.IsConfigured)
                await CheckForUpdatesAsync(silent: true);
        }

        private async void BtnCheckUpdates_Click(object sender, RoutedEventArgs e)
        {
            if (!_updates.IsConfigured)
            {
                MessageBox.Show("Адресу сервера оновлень ще не налаштовано.\n\n" +
                                $"Вкажіть посилання на update.json у полі «UpdateUrl» файлу:\n{AppSettings.SettingsFilePath}",
                    "Оновлення", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            await CheckForUpdatesAsync(silent: false);
        }

        private void ChkAutoUpdate_Click(object sender, RoutedEventArgs e)
        {
            _settings.CheckUpdatesOnStart = ChkAutoUpdate.IsChecked == true;
            _settings.Save();
        }

        private async Task CheckForUpdatesAsync(bool silent)
        {
            BtnCheckUpdates.IsEnabled = false;
            TxtUpdateStatus.Text = "Перевірка...";
            try
            {
                var manifest = await _updates.CheckAsync();
                if (manifest == null)
                {
                    TxtUpdateStatus.Text = $"Встановлено актуальну версію ({AppInfo.VersionText}). Перевірено {DateTime.Now:dd.MM.yyyy HH:mm}";
                    if (!silent) MessageBox.Show("У вас остання версія програми.", "Оновлення", MessageBoxButton.OK, MessageBoxImage.Information);
                    return;
                }

                TxtUpdateStatus.Text = $"Доступна нова версія {manifest.Version}";
                string notes = string.IsNullOrWhiteSpace(manifest.Notes) ? "" : $"\n\nЩо нового:\n{manifest.Notes.Trim()}";
                if (manifest.Mandatory)
                {
                    MessageBox.Show($"Доступна обов'язкова нова версія {manifest.Version} (у вас {AppInfo.VersionText}).{notes}\n\nЗараз буде встановлено оновлення.",
                        "Оновлення програми", MessageBoxButton.OK, MessageBoxImage.Information);
                }
                else if (MessageBox.Show($"Доступна нова версія {manifest.Version} (у вас {AppInfo.VersionText}).{notes}\n\nОновити зараз?",
                             "Оновлення програми", MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes)
                {
                    return;
                }
                await InstallUpdateAsync(manifest);
            }
            catch (Exception ex)
            {
                TxtUpdateStatus.Text = "Не вдалося перевірити оновлення: " + ex.Message;
                if (!silent) ShowError("Оновлення", ex);
            }
            finally
            {
                BtnCheckUpdates.IsEnabled = true;
            }
        }

        private async Task InstallUpdateAsync(UpdateManifest manifest)
        {
            if (_busy)
            {
                MessageBox.Show("Зачекайте завершення поточної операції та повторіть оновлення в розділі «Довідка».", "Оновлення");
                return;
            }
            BeginOperation($"Завантаження оновлення {manifest.Version}...", true);
            string installer;
            try
            {
                installer = await _updates.DownloadAsync(manifest, CreateProgress(), _operationCts!.Token);
            }
            catch (OperationCanceledException)
            {
                EndOperation("Оновлення скасовано");
                return;
            }
            catch (Exception ex)
            {
                EndOperation("Помилка завантаження оновлення");
                ShowError("Оновлення", ex);
                return;
            }
            EndOperation("Оновлення завантажено");

            try
            {
                UpdateService.RunInstaller(installer);
            }
            catch (Exception ex)
            {
                ShowError("Не вдалося запустити встановлення", ex);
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
