namespace TPDSSDataManager.Services
{
    /// <summary>
    /// Журнал технічних помилок (TPDSS_Errors.txt) у папці результату.
    /// Файл створюється лише тоді, коли сталася помилка.
    /// </summary>
    public class SimpleLogger
    {
        private readonly string _logFilePath;

        public SimpleLogger(string targetDirectory)
        {
            _logFilePath = Path.Combine(targetDirectory, "TPDSS_Errors.txt");
            try { if (File.Exists(_logFilePath)) File.Delete(_logFilePath); } catch { }
        }

        public string LogFilePath => _logFilePath;

        public void LogError(string context, string errorMessage)
        {
            try
            {
                File.AppendAllText(_logFilePath, $"[{DateTime.Now:dd.MM.yyyy HH:mm:ss}] [{context}] {errorMessage}{Environment.NewLine}");
            }
            catch { }
        }
    }
}
