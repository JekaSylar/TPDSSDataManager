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
            ShowWhatsNewIfUpdated();
            if (_settings.CheckUpdatesOnStart && _updates.IsConfigured)
                await CheckForUpdatesAsync(auto: true);
        }

        /// <summary>
        /// Перший запуск після оновлення: показуємо, що програму оновлено і що змінилось, —
        /// щоб користувач розумів, чому програма щойно закрилася і відкрилася знову.
        /// </summary>
        private void ShowWhatsNewIfUpdated()
        {
            string? last = _settings.LastRunVersion;
            _settings.LastRunVersion = AppInfo.VersionText;
            _settings.Save();
            // Нова установка — нічого не показуємо. Налаштування без LastRunVersion — це попередня версія програми.
            if (_settings.IsFirstRun || last == AppInfo.VersionText) return;
            if (last != null && Version.TryParse(last, out var lv) && lv >= AppInfo.Version) return;
            AppLog.Info("Оновлення", $"Програму оновлено до версії {AppInfo.VersionText}" + (last != null ? $" (була {last})" : ""));
            new UpdateWindow(AppInfo.VersionText, AppInfo.WhatsNew) { Owner = this }.ShowDialog();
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
            // Оновлення вже знайдено під час запуску, але його відклали — одразу пропонуємо встановити
            if (_pendingUpdate != null) InstallUpdate(_pendingUpdate, countdown: false);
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
            BtnCheckUpdates.Content = _pendingUpdate != null ? $"Оновити до версії {_pendingUpdate.Version}" : "Перевірити оновлення";
            BtnCheckUpdates.Style = (Style)FindResource(_pendingUpdate != null ? "PrimaryButton" : "BaseButton");
        }

        /// <param name="auto">
        /// true — перевірка під час запуску: вікно оновлення відкривається з відліком і, якщо його не відкласти,
        /// оновлення почнеться саме; якщо сервер не відповідає, мовчки працюємо далі.
        /// false — користувач натиснув «Перевірити оновлення».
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
                // Поки йшла перевірка, користувач міг уже почати роботу — тоді не заважаємо,
                // а пропонуємо оновитися кнопкою в боковому меню.
                if (auto && _busy) return;
                // Якщо користувач уже щось відкрив, оновлення само не почнеться — лише за кнопкою
                bool untouched = _sourcePath == null && _pieces.Count == 0 && _checkPiece == null;
                InstallUpdate(manifest, countdown: auto && untouched);
            }
            catch (Exception ex)
            {
                // Сервер недоступний, файлу ще немає тощо — програма просто працює далі
                TxtUpdateStatus.Text = $"Не вдалося перевірити оновлення ({ex.Message}). Програма працює як звичайно.";
                if (!auto) AppLog.Warn("Оновлення", "Не вдалося перевірити оновлення: " + ex.Message, ex.ToString());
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

        /// <summary>
        /// Відкриває вікно оновлення. Користувач бачить, що буде оновлення і що програма закриється й відкриється знову;
        /// може відкласти його (якщо воно не обов'язкове). Після завантаження запускає інсталятор і закриває програму.
        /// </summary>
        /// <param name="countdown">Під час запуску: оновлення почнеться саме після відліку, якщо його не відкласти.</param>
        private void InstallUpdate(UpdateManifest manifest, bool countdown)
        {
            if (_busy)
            {
                MessageBox.Show("Зачекайте завершення поточної операції та повторіть оновлення.", "Оновлення");
                return;
            }

            var win = new UpdateWindow(_updates, manifest, countdown) { Owner = this };
            if (win.ShowDialog() != true || win.InstallerPath == null)
            {
                TxtStatus.Text = $"Оновлення до версії {manifest.Version} відкладено — кнопка «Оновити» внизу ліворуч";
                AppLog.Info("Оновлення", $"Оновлення до версії {manifest.Version} відкладено");
                UpdateSideUpdateButton();
                return;
            }

            try
            {
                UpdateService.RunInstaller(win.InstallerPath);
            }
            catch (Exception ex)
            {
                // Наприклад, користувач відмовився в запиті прав адміністратора (UAC): код 1223
                string reason = ex is System.ComponentModel.Win32Exception { NativeErrorCode: 1223 }
                    ? "у запиті Windows не надано дозвіл на встановлення" : ex.Message;
                TxtStatus.Text = "Оновлення не встановлено — програма працює далі";
                AppLog.Error("Оновлення", $"Не вдалося запустити встановлення версії {manifest.Version}: {reason}", ex);
                TxtUpdateStatus.Text = "Оновлення не встановлено: " + reason;
                MessageBox.Show("Оновлення не встановлено: " + reason + ".\n\nПрограма працює далі. " +
                                "Щоб оновитися, натисніть «Оновити» внизу ліворуч і в запиті Windows оберіть «Так».",
                    "Оновлення", MessageBoxButton.OK, MessageBoxImage.Warning);
                UpdateSideUpdateButton();
                return;
            }
            AppLog.Info("Оновлення", $"Встановлення версії {manifest.Version}: програма закривається і відкриється знову");
            _settings.Save();
            _busy = false;
            Application.Current.Shutdown();
        }
    }
}
