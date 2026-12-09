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
            ChkOnlyEditable.IsChecked = _mergeService.OnlyEditableFields = _settings.OnlyEditableFields;
            _updates = new UpdateService(_settings.EffectiveUpdateUrl);
            if (!_updates.IsConfigured) TxtUpdateStatus.Text = "Адресу сервера оновлень не налаштовано";
            _clock.Tick += (_, _) => UpdateProgressText();

            if (_settings.OriginalPath != null && File.Exists(_settings.OriginalPath))
                SetOriginal(_settings.OriginalPath, analyze: false);
            UpdateOriginalCard();
            MergeHint.Visibility = _settings.MergeHintDismissed ? Visibility.Collapsed : Visibility.Visible;

            UpdateRestoreLink();
            UpdateCheckOriginalCard();
            InitJournal();
            TxtWhatsNewTitle.Text = $"Що нового у версії {AppInfo.VersionText}";
            TxtWhatsNew.Text = AppInfo.WhatsNew;
            WhatsNewCard.Visibility = AppInfo.WhatsNew.Length > 0 ? Visibility.Visible : Visibility.Collapsed;

            NavSplit.IsChecked = true;
        }

        // ================================================================ НАВІГАЦІЯ

        private void Nav_Checked(object sender, RoutedEventArgs e)
        {
            if (PageSplit == null) return;
            PageSplit.Visibility = NavSplit.IsChecked == true ? Visibility.Visible : Visibility.Collapsed;
            PageMerge.Visibility = NavMerge.IsChecked == true ? Visibility.Visible : Visibility.Collapsed;
            PageCheck.Visibility = NavCheck.IsChecked == true ? Visibility.Visible : Visibility.Collapsed;
            PageJournal.Visibility = NavJournal.IsChecked == true ? Visibility.Visible : Visibility.Collapsed;
            PageHelp.Visibility = NavHelp.IsChecked == true ? Visibility.Visible : Visibility.Collapsed;
            if (NavHelp.IsChecked == true) UpdateHelpState();
            if (NavJournal.IsChecked == true) MarkJournalSeen();
            // Вихідну базу змінили на іншій сторінці — повторюємо перевірку файлу з новою базою
            if (NavCheck.IsChecked == true && _checkPiece != null && _checkedAgainst != _originalPath && !_busy)
                _ = RunCheckAsync();
        }

        /// <summary>Блок «Стан» у довідці: чи є Access Database Engine, яка вихідна база обрана.</summary>
        private void UpdateHelpState()
        {
            bool dao = Type.GetTypeFromProgID("DAO.DBEngine.120") != null;
            TxtDaoMark.Text = dao ? "✓" : "✕";
            TxtDaoMark.Foreground = (System.Windows.Media.Brush)FindResource(dao ? "SuccessBrush" : "DangerBrush");
            TxtDaoState.Text = dao ? "Access Database Engine встановлено"
                : "Не знайдено Access Database Engine (x64) — без нього програма не може читати бази. Встановіть MS Access або Access Database Engine x64.";

            bool orig = _originalPath != null && File.Exists(_originalPath);
            TxtHelpOriginalMark.Text = orig ? "✓" : "!";
            TxtHelpOriginalMark.Foreground = (System.Windows.Media.Brush)FindResource(orig ? "SuccessBrush" : "WarningBrush");
            TxtHelpOriginal.Text = orig ? $"Вихідна база: {Path.GetFileName(_originalPath)} (від {File.GetLastWriteTime(_originalPath!):dd.MM.yyyy})"
                : "Вихідну базу не обрано — її можна обрати на сторінці «Склейка» чи «Перевірка файлу»";

            string? dir = _settings.LastResultPath != null ? Path.GetDirectoryName(_settings.LastResultPath) : null;
            BtnOpenLastResult.Visibility = dir != null && Directory.Exists(dir) ? Visibility.Visible : Visibility.Collapsed;
        }

        private void BtnOpenLastResult_Click(object sender, RoutedEventArgs e)
        {
            if (_settings.LastResultPath == null) return;
            OpenInExplorer(File.Exists(_settings.LastResultPath) ? _settings.LastResultPath : Path.GetDirectoryName(_settings.LastResultPath)!);
        }

        private void BtnOpenSettingsFolder_Click(object sender, RoutedEventArgs e)
        {
            string dir = Path.GetDirectoryName(AppSettings.SettingsFilePath)!;
            Directory.CreateDirectory(dir);
            OpenInExplorer(File.Exists(AppSettings.SettingsFilePath) ? AppSettings.SettingsFilePath : dir);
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
            ChkOnlyEditable.IsEnabled = idle;
            BtnRestoreSession.IsEnabled = idle;
            BtnSideUpdate.IsEnabled = idle;
            BtnCheckOriginal.IsEnabled = idle;
            BtnCheckPick.IsEnabled = idle;
            BtnCheckToMerge.IsEnabled = idle;
            CmbCheckFiles.IsEnabled = idle;
            PageCheck.AllowDrop = idle;
        }

        /// <summary>Показує помилку і записує її в журнал (з технічними подробицями для розробника).</summary>
        private void ShowError(string title, Exception ex)
        {
            AppLog.Error(CurrentArea, $"{title}: {ex.Message}", ex);
            MessageBox.Show(ex.Message + "\n\nПодробиці збережено в розділі «Журнал».", title, MessageBoxButton.OK, MessageBoxImage.Error);
        }

        /// <summary>Розділ програми для журналу — за відкритою сторінкою.</summary>
        private string CurrentArea =>
            NavSplit.IsChecked == true ? "Розбивка"
            : NavMerge.IsChecked == true ? "Склейка"
            : NavCheck.IsChecked == true ? "Перевірка файлу"
            : "Програма";

        private static string Duration(TimeSpan t) => $"{(int)t.TotalMinutes}:{t.Seconds:00}";

        private static void OpenInExplorer(string path)
        {
            try
            {
                if (File.Exists(path)) Process.Start("explorer.exe", $"/select,\"{path}\"");
                else if (Directory.Exists(path)) Process.Start("explorer.exe", $"\"{path}\"");
            }
            catch { }
        }

        /// <summary>
        /// Якщо якась із баз зараз відкрита в Access, попереджає: копія відкритої бази може вийти неповною,
        /// якщо в ній саме щось змінюють. Повертає true, якщо можна продовжувати.
        /// </summary>
        private bool ConfirmNotOpenInAccess(IEnumerable<string> paths, string action)
        {
            while (true)
            {
                var open = paths.Where(Dao.IsOpenElsewhere).ToList();
                if (open.Count == 0) return true;
                string list = string.Join("\n", open.Take(10).Select(p => "• " + p));
                if (open.Count > 10) list += $"\n… та ще {open.Count - 10}";
                var answer = MessageBox.Show(
                    $"Зараз відкрито в Access (чи іншій програмі):\n\n{list}\n\n" +
                    $"Якщо в базі саме щось змінюють, {action} може взяти неповні дані. Закрийте Access і натисніть «Так», " +
                    "щоб перевірити ще раз. «Ні» — продовжити все одно, «Скасувати» — повернутися.",
                    "База відкрита в Access", MessageBoxButton.YesNoCancel, MessageBoxImage.Warning, MessageBoxResult.Yes);
                if (answer == MessageBoxResult.No) return true;
                if (answer != MessageBoxResult.Yes) return false;
            }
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
    }
}
