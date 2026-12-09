using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;
using Microsoft.Win32;
using TPDSSDataManager.Services;

namespace TPDSSDataManager
{
    public partial class MainWindow
    {
        // ================================================================ ЖУРНАЛ

        /// <summary>Записи журналу, найновіші — зверху.</summary>
        private readonly ObservableCollection<LogEntry> _journal = new();
        private ICollectionView? _journalView;

        private void InitJournal()
        {
            foreach (var e in Enumerable.Reverse(AppLog.GetAll())) _journal.Add(e);
            _journalView = CollectionViewSource.GetDefaultView(_journal);
            _journalView.Filter = JournalFilter;
            GridJournal.ItemsSource = _journalView;
            TxtJournalSubtitle.Text = "Що робила програма і які були помилки — з датою та подробицями. Зберігаються останні " +
                                      $"{AppLog.MaxEntries} записів, старіші видаляються автоматично, тож журнал не розростається.";

            AppLog.Added += e => Dispatcher.BeginInvoke(() =>
            {
                _journal.Insert(0, e);
                while (_journal.Count > AppLog.MaxEntries) _journal.RemoveAt(_journal.Count - 1);
                if (NavJournal.IsChecked == true) MarkJournalSeen();
                UpdateJournalInfo();
            });
            AppLog.Cleared += () => Dispatcher.BeginInvoke(() =>
            {
                _journal.Clear();
                UpdateJournalInfo();
            });
            UpdateJournalInfo();
        }

        private bool JournalFilter(object o)
        {
            if (o is not LogEntry e) return false;
            int level = CmbJournalFilter.SelectedIndex;
            if (level == 1 && e.Level == LogLevel.Info) return false;
            if (level == 2 && e.Level != LogLevel.Error) return false;
            string q = TxtJournalSearch.Text.Trim();
            return q.Length == 0
                   || e.Message.Contains(q, StringComparison.CurrentCultureIgnoreCase)
                   || e.Area.Contains(q, StringComparison.CurrentCultureIgnoreCase)
                   || (e.Details?.Contains(q, StringComparison.CurrentCultureIgnoreCase) ?? false);
        }

        private void JournalFilter_Changed(object sender, RoutedEventArgs e)
        {
            if (_journalView == null) return;
            _journalView.Refresh();
            UpdateJournalInfo();
        }

        /// <summary>Кількість записів, порожній стан і позначка «нових помилок» у меню.</summary>
        private void UpdateJournalInfo()
        {
            if (_journalView == null) return;
            int shown = _journalView.Cast<object>().Count();
            int errors = _journal.Count(e => e.Level == LogLevel.Error);
            TxtJournalCount.Text = _journal.Count == 0 ? ""
                : (shown == _journal.Count ? $"записів: {shown}" : $"показано {shown} з {_journal.Count}") +
                  (errors > 0 ? $" · помилок: {errors}" : "");
            TxtJournalEmpty.Text = _journal.Count == 0
                ? "Журнал порожній. Тут з'являтимуться підсумки розбивки, склейки, перевірок і всі помилки."
                : "Немає записів за цим фільтром";
            TxtJournalEmpty.Visibility = shown == 0 ? Visibility.Visible : Visibility.Collapsed;

            DateTime seen = _settings.JournalSeenAt ?? DateTime.MinValue;
            int unseen = _journal.Count(e => e.Level == LogLevel.Error && e.Time > seen);
            TxtNavJournalSub.Text = unseen > 0 ? $"⚠ нових помилок: {unseen}" : "події та помилки";
            if (unseen > 0)
                TxtNavJournalSub.Foreground = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(0xFC, 0xA5, 0xA5));
            else TxtNavJournalSub.ClearValue(TextBlock.ForegroundProperty);
            TxtNavJournalSub.Opacity = unseen > 0 ? 1 : 0.7;
        }

        /// <summary>Користувач відкрив журнал — помилки вже не «нові».</summary>
        private void MarkJournalSeen()
        {
            _settings.JournalSeenAt = DateTime.Now;
            _settings.Save();
            UpdateJournalInfo();
        }

        private void GridJournal_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            var entry = GridJournal.SelectedItem as LogEntry;
            TxtJournalDetails.Text = entry != null ? entry.ToText() : "Оберіть запис у списку, щоб побачити подробиці.";
            BtnJournalCopyOne.Visibility = entry != null ? Visibility.Visible : Visibility.Hidden;
        }

        /// <summary>Текст для копіювання: версія програми, щоб розробник знав, де шукати, і записи з подробицями.</summary>
        private static string JournalText(IEnumerable<LogEntry> entries)
        {
            var sb = new StringBuilder();
            sb.AppendLine($"{AppInfo.ProductName}, версія {AppInfo.VersionText} · {Environment.OSVersion.VersionString} · скопійовано {DateTime.Now:dd.MM.yyyy HH:mm}");
            sb.AppendLine();
            foreach (var e in entries) sb.AppendLine(e.ToText()).AppendLine();
            return sb.ToString().TrimEnd();
        }

        private List<LogEntry> SelectedOrShownJournal()
        {
            var selected = GridJournal.SelectedItems.Cast<LogEntry>().ToList();
            var list = selected.Count > 0 ? selected : _journalView?.Cast<LogEntry>().ToList() ?? new List<LogEntry>();
            return list.OrderByDescending(e => e.Time).ToList();
        }

        private void CopyJournal(List<LogEntry> entries)
        {
            if (entries.Count == 0) return;
            try
            {
                Clipboard.SetText(JournalText(entries));
                TxtStatus.Text = $"Скопійовано записів журналу: {entries.Count} — можна вставити в лист чи месенджер";
            }
            catch (Exception ex)
            {
                MessageBox.Show("Не вдалося скопіювати: " + ex.Message, "Журнал", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }

        private void BtnJournalCopy_Click(object sender, RoutedEventArgs e) => CopyJournal(SelectedOrShownJournal());

        private void GridJournal_Copy(object sender, ExecutedRoutedEventArgs e) =>
            CopyJournal(GridJournal.SelectedItems.Cast<LogEntry>().OrderByDescending(x => x.Time).ToList());

        private void BtnJournalCopyOne_Click(object sender, RoutedEventArgs e)
        {
            if (GridJournal.SelectedItem is LogEntry entry) CopyJournal(new List<LogEntry> { entry });
        }

        private void BtnJournalSave_Click(object sender, RoutedEventArgs e)
        {
            var entries = _journalView?.Cast<LogEntry>().ToList() ?? new List<LogEntry>();
            if (entries.Count == 0) return;
            var dlg = new SaveFileDialog
            {
                Filter = "Текстовий файл (*.txt)|*.txt",
                FileName = $"Журнал_TPDSS_{DateTime.Now:yyyy-MM-dd_HH-mm}.txt",
                Title = "Зберегти журнал"
            };
            if (dlg.ShowDialog(this) != true) return;
            try
            {
                File.WriteAllText(dlg.FileName, JournalText(entries), new UTF8Encoding(true));
                TxtStatus.Text = $"Журнал збережено: {dlg.FileName}";
            }
            catch (Exception ex)
            {
                MessageBox.Show("Не вдалося зберегти: " + ex.Message, "Журнал", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }

        private void BtnOpenJournal_Click(object sender, RoutedEventArgs e) => NavJournal.IsChecked = true;

        private void BtnJournalClear_Click(object sender, RoutedEventArgs e)
        {
            if (_journal.Count == 0) return;
            if (MessageBox.Show($"Видалити всі записи журналу ({_journal.Count})? Це не можна скасувати.", "Очистити журнал",
                    MessageBoxButton.YesNo, MessageBoxImage.Question, MessageBoxResult.No) != MessageBoxResult.Yes)
                return;
            AppLog.Clear();
            TxtStatus.Text = "Журнал очищено";
        }
    }
}
