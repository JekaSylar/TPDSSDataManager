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
                Shutdown(await SelfTest.RunAsync(e.Args));
                return;
            }

            DispatcherUnhandledException += OnUnhandledException;
            MainWindow = new MainWindow();
            MainWindow.Show();
        }

        private void OnUnhandledException(object sender, DispatcherUnhandledExceptionEventArgs e)
        {
            MessageBox.Show("Непередбачена помилка: " + e.Exception.Message, "Помилка", MessageBoxButton.OK, MessageBoxImage.Error);
            e.Handled = true;
        }

        protected override void OnExit(ExitEventArgs e)
        {
            InputFiles.CleanupTemp();
            base.OnExit(e);
        }
    }
}
