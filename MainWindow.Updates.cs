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
}
