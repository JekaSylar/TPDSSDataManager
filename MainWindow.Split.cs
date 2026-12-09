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
        // Розбивка
        private string? _sourcePath;
        private List<TreeNode> _nodes = new();
        private string? _lastSplitDir;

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
            if (!ConfirmNotOpenInAccess(new[] { _sourcePath }, "розбивка")) return;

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
                AppLog.Info("Розбивка", $"Створено {created.Count} файлів з {Path.GetFileName(_sourcePath)} за {Duration(_operationTimer.Elapsed)}",
                    $"Вихідна база: {_sourcePath}\nПапка: {outputDir}\nСтиснення: {(ChkCompact.IsChecked == true ? "так" : "ні")}, zip: {(ChkZip.IsChecked == true ? "так" : "ні")}\n" +
                    "Файли:\n" + string.Join("\n", tasks.Select(t => $"  {t.FileName} — {t.SspName}" + (t.SpName != null ? $" / {t.SpName}" : ""))));
                EndOperation($"✓ Розбивку завершено: {created.Count} файлів");
            }
            catch (OperationCanceledException)
            {
                AppLog.Warn("Розбивка", "Розбивку скасовано користувачем", $"Папка: {outputDir}");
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
    }
}
