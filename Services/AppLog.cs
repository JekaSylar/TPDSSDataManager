using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace TPDSSDataManager.Services
{
    public enum LogLevel { Info, Warning, Error }

    /// <summary>Запис журналу: що сталося, коли і в якому розділі програми.</summary>
    public class LogEntry
    {
        [JsonPropertyName("t")] public DateTime Time { get; init; }
        [JsonPropertyName("l")] public LogLevel Level { get; init; }
        [JsonPropertyName("a")] public string Area { get; init; } = "";
        [JsonPropertyName("m")] public string Message { get; init; } = "";
        /// <summary>Технічні подробиці: текст помилки зі стеком, перелік файлів тощо.</summary>
        [JsonPropertyName("d")] public string? Details { get; init; }

        [JsonIgnore] public string TimeText => Time.ToString("dd.MM.yyyy HH:mm:ss");
        [JsonIgnore] public string LevelText => Level switch { LogLevel.Error => "Помилка", LogLevel.Warning => "Увага", _ => "Подія" };
        [JsonIgnore] public string Icon => Level switch { LogLevel.Error => "✕", LogLevel.Warning => "!", _ => "•" };
        [JsonIgnore] public bool HasDetails => !string.IsNullOrWhiteSpace(Details);

        /// <summary>Повний текст запису — для копіювання та збереження у файл.</summary>
        public string ToText()
        {
            var sb = new StringBuilder($"[{TimeText}] {LevelText} · {Area}: {Message}");
            if (HasDetails) sb.AppendLine().Append(Details!.TrimEnd());
            return sb.ToString();
        }
    }

    /// <summary>
    /// Журнал програми: підсумки розбивки, склейки, перевірок, оновлень і всі помилки.
    /// Зберігається у %AppData%\TPDSSDataManager\journal.jsonl (рядок на запис). Розмір обмежено:
    /// лишаються останні <see cref="MaxEntries"/> записів, старіші видаляються автоматично.
    /// Потокобезпечний: писати можна з будь-якого потоку.
    /// </summary>
    public static class AppLog
    {
        public const int MaxEntries = 1000;
        /// <summary>Довгі подробиці (стеки помилок) обрізаються, щоб журнал не розростався.</summary>
        private const int MaxDetails = 8000;

        private static readonly string FilePath = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "TPDSSDataManager", "journal.jsonl");
        private static readonly object Sync = new();
        private static List<LogEntry>? _entries;
        /// <summary>Скільки рядків зараз у файлі (разом зі старими й пошкодженими) — за цим вирішуємо, коли його стиснути.</summary>
        private static int _fileLines;

        /// <summary>Вимкнено під час самоперевірки (--selftest), щоб не засмічувати журнал користувача.</summary>
        public static bool Enabled { get; set; } = true;

        public static string JournalFilePath => FilePath;

        /// <summary>Новий запис (може надійти з фонового потоку).</summary>
        public static event Action<LogEntry>? Added;
        /// <summary>Журнал очищено.</summary>
        public static event Action? Cleared;

        public static void Info(string area, string message, string? details = null) => Write(LogLevel.Info, area, message, details);
        public static void Warn(string area, string message, string? details = null) => Write(LogLevel.Warning, area, message, details);
        public static void Error(string area, string message, Exception? ex = null) => Write(LogLevel.Error, area, message, ex?.ToString());
        public static void Error(string area, string message, string? details) => Write(LogLevel.Error, area, message, details);

        /// <summary>Копія всіх записів, від найстарішого до найновішого.</summary>
        public static List<LogEntry> GetAll()
        {
            lock (Sync) return new List<LogEntry>(Load());
        }

        public static void Write(LogLevel level, string area, string message, string? details = null)
        {
            if (!Enabled) return;
            if (details is { Length: > MaxDetails }) details = details[..MaxDetails] + "\n… (обрізано)";
            var entry = new LogEntry { Time = DateTime.Now, Level = level, Area = area, Message = message, Details = details };
            lock (Sync)
            {
                var list = Load();
                list.Add(entry);
                try
                {
                    Directory.CreateDirectory(Path.GetDirectoryName(FilePath)!);
                    // Переписуємо файл лише зрідка: коли в ньому стало на 20% більше рядків за межу
                    if (_fileLines + 1 > MaxEntries * 6 / 5)
                    {
                        if (list.Count > MaxEntries) list.RemoveRange(0, list.Count - MaxEntries);
                        File.WriteAllLines(FilePath, list.Select(Serialize), new UTF8Encoding(false));
                        _fileLines = list.Count;
                    }
                    else
                    {
                        File.AppendAllText(FilePath, Serialize(entry) + "\n", new UTF8Encoding(false));
                        _fileLines++;
                    }
                }
                catch { } // журнал не повинен заважати роботі
                if (list.Count > MaxEntries) list.RemoveRange(0, list.Count - MaxEntries);
            }
            try { Added?.Invoke(entry); } catch { }
        }

        public static void Clear()
        {
            lock (Sync)
            {
                _entries = new List<LogEntry>();
                _fileLines = 0;
                try { File.Delete(FilePath); } catch { }
            }
            try { Cleared?.Invoke(); } catch { }
        }

        // Кирилиця без \uXXXX: файл удвічі менший і його можна прочитати блокнотом
        private static readonly JsonSerializerOptions Json = new()
        {
            Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
            Converters = { new JsonStringEnumConverter() }
        };

        private static string Serialize(LogEntry e) => JsonSerializer.Serialize(e, Json);

        private static List<LogEntry> Load()
        {
            if (_entries != null) return _entries;
            _entries = new List<LogEntry>();
            try
            {
                if (File.Exists(FilePath))
                    foreach (var line in File.ReadLines(FilePath, Encoding.UTF8))
                    {
                        if (string.IsNullOrWhiteSpace(line)) continue;
                        _fileLines++;
                        try { if (JsonSerializer.Deserialize<LogEntry>(line, Json) is { } e) _entries.Add(e); }
                        catch (JsonException) { } // пошкоджений рядок (наприклад, після збою живлення) пропускаємо
                    }
                if (_entries.Count > MaxEntries) _entries.RemoveRange(0, _entries.Count - MaxEntries);
            }
            catch { }
            return _entries;
        }
    }
}
