using System.Windows;
using System.Windows.Threading;
using TPDSSDataManager.Services;

namespace TPDSSDataManager
{
    public partial class App : Application
    {
        protected override async void OnStartup(StartupEventArgs e)
        {
            base.OnStartup(e);

            // Самоперевірка перед випуском: без вікна, результат — у файлі звіту та коді завершення
            if (e.Args.Any(a => a.Equals(SelfTest.Switch, StringComparison.OrdinalIgnoreCase)))
            {
                ShutdownMode = ShutdownMode.OnExplicitShutdown;
                AppLog.Enabled = false;
                Shutdown(await SelfTest.RunAsync(e.Args));
                return;
            }

            DispatcherUnhandledException += OnUnhandledException;
            MainWindow = new MainWindow();
            MainWindow.Show();
        }

        private void OnUnhandledException(object sender, DispatcherUnhandledExceptionEventArgs e)
        {
            AppLog.Error("Програма", "Непередбачена помилка: " + e.Exception.Message, e.Exception);
            MessageBox.Show("Непередбачена помилка: " + e.Exception.Message + "\n\nПодробиці збережено в розділі «Журнал».",
                "Помилка", MessageBoxButton.OK, MessageBoxImage.Error);
            e.Handled = true;
        }

        protected override void OnExit(ExitEventArgs e)
        {
            InputFiles.CleanupTemp();
            base.OnExit(e);
        }
    }
}
