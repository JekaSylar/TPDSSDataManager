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
                AppLog.Info("Excel", $"Зміни {included.Count} файлів ({review.Changes.Count}) збережено в {Path.GetFileName(dlg.FileName)}", dlg.FileName);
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
    }
}
