using System.Windows;
using System.Windows.Threading;
using TPDSSDataManager.Services;

namespace TPDSSDataManager
{
    /// <summary>
    /// Вікно оновлення: пропонує нову версію (під час запуску — з відліком до автоматичного оновлення),
    /// показує завантаження і попереджає, що програма закриється та відкриється знову.
    /// Після успішного завантаження <see cref="InstallerPath"/> містить шлях до інсталятора.
    /// Також показує «Програму оновлено» при першому запуску нової версії.
    /// </summary>
    public partial class UpdateWindow : Window
    {
        /// <summary>Скільки секунд чекати, перш ніж оновлення під час запуску почнеться саме.</summary>
        private const int OfferSeconds = 20;
        /// <summary>Скільки секунд показувати «програма зараз закриється» перед запуском інсталятора.</summary>
        private const int CloseSeconds = 4;

        private enum Stage { Offer, Downloading, Closing, Failed, Installed }

        private readonly UpdateService? _updates;
        private readonly UpdateManifest? _manifest;
        private readonly DispatcherTimer _timer = new() { Interval = TimeSpan.FromSeconds(1) };
        private CancellationTokenSource? _cts;
        private Stage _stage;
        private int _secondsLeft;

        public string? InstallerPath { get; private set; }

        /// <param name="countdown">true — вікно відкрилося саме під час запуску: оновлення почнеться після відліку.</param>
        public UpdateWindow(UpdateService updates, UpdateManifest manifest, bool countdown)
        {
            InitializeComponent();
            _updates = updates;
            _manifest = manifest;
            _timer.Tick += Timer_Tick;

            TxtTitle.Text = $"Доступна нова версія {manifest.Version}";
            TxtSubtitle.Text = $"У вас встановлено версію {AppInfo.VersionText}" + (manifest.Mandatory ? " · оновлення обов'язкове" : "");
            SetNotes(manifest.Notes);
            ShowOffer(countdown || manifest.Mandatory);
        }

        /// <summary>Перший запуск після оновлення: «Програму оновлено до версії …».</summary>
        public UpdateWindow(string version, string? notes)
        {
            InitializeComponent();
            _stage = Stage.Installed;
            Title = "Програму оновлено";
            IconCircle.Background = (System.Windows.Media.Brush)FindResource("SuccessSoftBrush");
            TxtIcon.Text = "";
            TxtIcon.Foreground = (System.Windows.Media.Brush)FindResource("SuccessBrush");
            TxtTitle.Text = $"Програму оновлено до версії {version}";
            TxtSubtitle.Text = "Оновлення встановлено, можна працювати далі.";
            SetNotes(notes);
            TxtInfo.Visibility = Visibility.Collapsed;
            BtnSecondary.Visibility = Visibility.Collapsed;
            BtnPrimary.Content = "Добре";
            BtnPrimary.IsDefault = true;
        }

        private void SetNotes(string? notes)
        {
            TxtNotes.Text = notes?.Trim() ?? "";
            NotesPanel.Visibility = TxtNotes.Text.Length > 0 ? Visibility.Visible : Visibility.Collapsed;
        }

        // ------------------------------------------------------------------ СТАДІЇ

        private void ShowOffer(bool countdown)
        {
            _stage = Stage.Offer;
            ProgressArea.Visibility = Visibility.Collapsed;
            TxtError.Visibility = Visibility.Collapsed;
            TxtInfo.Text = "Оновлення займе близько хвилини: програма закриється, встановить нову версію і сама відкриється знову. " +
                           "Якщо Windows запитає дозвіл на зміни — натисніть «Так».";
            BtnSecondary.Content = "Пізніше";
            BtnSecondary.Visibility = _manifest!.Mandatory ? Visibility.Collapsed : Visibility.Visible;
            BtnPrimary.IsEnabled = true;
            BtnPrimary.IsDefault = true;
            _secondsLeft = countdown ? OfferSeconds : 0;
            UpdateOfferText();
            if (countdown) _timer.Start();
        }

        private void UpdateOfferText()
        {
            if (_secondsLeft > 0)
            {
                BtnPrimary.Content = $"Оновити зараз ({_secondsLeft})";
                TxtInfo.Text = $"Оновлення почнеться автоматично через {_secondsLeft} с. " +
                               "Програма закриється, встановить нову версію і сама відкриється знову (близько хвилини). " +
                               (_manifest!.Mandatory ? "" : "Щоб спершу закінчити роботу, натисніть «Пізніше» — оновитися можна будь-коли кнопкою внизу ліворуч. ") +
                               "Якщо Windows запитає дозвіл на зміни — натисніть «Так».";
            }
            else BtnPrimary.Content = "Оновити зараз";
        }

        private async Task DownloadAsync()
        {
            _timer.Stop();
            _stage = Stage.Downloading;
            _cts = new CancellationTokenSource();
            TxtError.Visibility = Visibility.Collapsed;
            ProgressArea.Visibility = Visibility.Visible;
            Progress.Value = 0;
            TxtProgress.Text = "З'єднання з сервером...";
            TxtInfo.Text = "Завантаження нової версії. Після завантаження програма закриється, встановить оновлення і відкриється знову.";
            BtnPrimary.IsEnabled = false;
            BtnPrimary.Content = "Завантаження...";
            BtnSecondary.Content = "Скасувати";
            BtnSecondary.Visibility = Visibility.Visible;

            var progress = new Progress<(double Percent, string Text)>(p =>
            {
                Progress.Value = Math.Clamp(p.Percent, 0, 100);
                TxtProgress.Text = p.Text;
            });
            try
            {
                InstallerPath = await _updates!.DownloadAsync(_manifest!, progress, _cts.Token);
            }
            catch (OperationCanceledException)
            {
                _stage = Stage.Failed;
                _cts?.Dispose();
                _cts = null;
                DialogResult = false;
                return;
            }
            catch (Exception ex)
            {
                AppLog.Error("Оновлення", $"Не вдалося завантажити версію {_manifest!.Version}: {ex.Message}", ex);
                _stage = Stage.Failed;
                ProgressArea.Visibility = Visibility.Collapsed;
                TxtInfo.Text = "Програма працює як звичайно — оновитися можна пізніше.";
                TxtError.Text = "Не вдалося завантажити оновлення: " + ex.Message;
                TxtError.Visibility = Visibility.Visible;
                BtnPrimary.IsEnabled = true;
                BtnPrimary.Content = "Спробувати ще раз";
                BtnSecondary.Content = "Закрити";
                return;
            }
            finally
            {
                _cts?.Dispose();
                _cts = null;
            }

            _stage = Stage.Closing;
            Progress.Value = 100;
            TxtProgress.Text = "Завантажено";
            BtnSecondary.Visibility = Visibility.Collapsed;
            BtnPrimary.IsEnabled = true;
            _secondsLeft = CloseSeconds;
            UpdateClosingText();
            _timer.Start();
        }

        private void UpdateClosingText()
        {
            TxtInfo.Text = $"Нову версію завантажено. Програма закриється через {_secondsLeft} с, встановить оновлення " +
                           "і сама відкриється знову — зачекайте близько хвилини. Якщо Windows запитає дозвіл на зміни — натисніть «Так».";
            BtnPrimary.Content = $"Встановити зараз ({_secondsLeft})";
        }

        private void Timer_Tick(object? sender, EventArgs e)
        {
            _secondsLeft--;
            if (_stage == Stage.Offer)
            {
                if (_secondsLeft <= 0) _ = DownloadAsync();
                else UpdateOfferText();
            }
            else if (_stage == Stage.Closing)
            {
                if (_secondsLeft <= 0) Finish();
                else UpdateClosingText();
            }
            else _timer.Stop();
        }

        private void Finish()
        {
            _timer.Stop();
            DialogResult = true;
        }

        // ------------------------------------------------------------------ КНОПКИ

        private async void BtnPrimary_Click(object sender, RoutedEventArgs e)
        {
            switch (_stage)
            {
                case Stage.Offer:
                case Stage.Failed:
                    await DownloadAsync();
                    break;
                case Stage.Closing:
                    Finish();
                    break;
                case Stage.Installed:
                    DialogResult = true;
                    break;
            }
        }

        private void BtnSecondary_Click(object sender, RoutedEventArgs e)
        {
            if (_stage == Stage.Downloading) _cts?.Cancel();
            else DialogResult = false;
        }

        private void Window_Closing(object? sender, System.ComponentModel.CancelEventArgs e)
        {
            // Обов'язкове оновлення не відкладається; завантаження спершу скасовуємо
            if (_stage == Stage.Offer && _manifest?.Mandatory == true && DialogResult == null) { e.Cancel = true; return; }
            if (_stage == Stage.Downloading)
            {
                _cts?.Cancel();
                e.Cancel = true;
                return;
            }
            _timer.Stop();
        }
    }
}
