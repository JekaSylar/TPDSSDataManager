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
            if (!ConfirmNotOpenInAccess(new[] { _originalPath }.Concat(included.Select(p => p.FilePath)), "склейка")) return;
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
                string details = $"Вихідна база: {_originalPath}\nРезультат: {m.ResultPath}\nЗвіт: {m.ReportPath}\n" +
                                 $"Оновлено рядків: {m.UpdatedRows}, нових: {m.NewRows}, багатозначних змін: {m.ComplexEdits}, " +
                                 $"не перенесено «чужих» правок: {m.SkippedForeignEdits}, захист: {(m.OnlyEditableFields ? "увімкнено" : "вимкнено")}\n" +
                                 $"Файли ({included.Count}):\n" + string.Join("\n", included.Select(p => "  " + p.DisplayName + " — " + p.Units));
                if (m.Verified)
                    AppLog.Info("Склейка", $"Склеєно {included.Count} файлів → {Path.GetFileName(m.ResultPath)} за {time}: оновлено {m.UpdatedRows} рядків" +
                                           (m.NewRows > 0 ? $", додано {m.NewRows}" : "") + ", перевірка пройдена", details);
                else
                    AppLog.Error("Склейка", $"Склейка {Path.GetFileName(m.ResultPath)}: перевірка знайшла розбіжностей {m.Mismatches} — дивіться звіт", details);
                if (m.Verified)
                {
                    TxtMergeSummary.Text = $"✓ Склейку завершено за {time}. Перевірка пройдена: оновлено {m.UpdatedRows} рядків" +
                                           (m.NewRows > 0 ? $", додано {m.NewRows}" : "") + ", розбіжностей немає." +
                                           (m.SkippedForeignEdits > 0 ? $" Не перенесено випадкових правок у полях, які управління не заповнює: {m.SkippedForeignEdits} (див. звіт)." : "");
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
                AppLog.Warn("Склейка", "Склейку скасовано користувачем, незавершений файл видалено", dlg.FileName);
                EndOperation("Склейку скасовано, незавершений файл видалено");
            }
            catch (Exception ex)
            {
                EndOperation("Помилка склейки");
                ShowError("Помилка склейки", ex);
            }
        }

        private async void ChkOnlyEditable_Click(object sender, RoutedEventArgs e)
        {
            bool on = ChkOnlyEditable.IsChecked == true;
            if (!on && MessageBox.Show("Вимкнути захист? Тоді в склеєну базу потраплять зміни в усіх полях, зокрема випадкові правки " +
                                       "назв, кодів і термінів, які управління не повинні змінювати.",
                    "Захист від випадкових правок", MessageBoxButton.YesNo, MessageBoxImage.Warning, MessageBoxResult.No) != MessageBoxResult.Yes)
            {
                ChkOnlyEditable.IsChecked = true;
                return;
            }
            _settings.OnlyEditableFields = _mergeService.OnlyEditableFields = on;
            _settings.Save();
            if (_pieces.Count > 0) await RunAnalysisAsync();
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
    }
}
