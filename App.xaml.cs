using System.Windows;
using System.Windows.Threading;
using TPDSSDataManager.Services;

namespace TPDSSDataManager
{
    public partial class App : Application
    {
        protected override void OnStartup(StartupEventArgs e)
        {
            base.OnStartup(e);
            DispatcherUnhandledException += OnUnhandledException;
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
