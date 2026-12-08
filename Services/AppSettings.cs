using System.Text.Json;

namespace TPDSSDataManager.Services
{
    /// <summary>Налаштування, що запам'ятовуються між запусками (останні шляхи).</summary>
    public class AppSettings
    {
        private static readonly string FilePath = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "TPDSSDataManager", "settings.json");

        /// <summary>Вихідна база, яку востаннє розбивали — потрібна для склейки.</summary>
        public string? OriginalPath { get; set; }
        public string? SplitOutputDir { get; set; }
        public string? PiecesDir { get; set; }
        public string? ResultDir { get; set; }
        public bool CompactPieces { get; set; } = true;
        public bool ZipPieces { get; set; }

        /// <summary>Користувач закрив підказку «Як склеїти» на сторінці склейки.</summary>
        public bool MergeHintDismissed { get; set; }

        /// <summary>Склеювати лише поля, які заповнюють управління (захист від випадкових правок).</summary>
        public bool OnlyEditableFields { get; set; } = true;


        /// <summary>Останню склейку: файли/архіви, з яких її зроблено, та куди збережено результат.</summary>
        public List<string> LastMergeSources { get; set; } = new();
        public string? LastResultPath { get; set; }
        public DateTime? LastMergeTime { get; set; }

        /// <summary>Адреса update.json; якщо не задано — використовується AppInfo.DefaultUpdateUrl.</summary>
        public string? UpdateUrl { get; set; }
        public bool CheckUpdatesOnStart { get; set; } = true;

        [System.Text.Json.Serialization.JsonIgnore]
        public string EffectiveUpdateUrl => string.IsNullOrWhiteSpace(UpdateUrl) ? AppInfo.DefaultUpdateUrl : UpdateUrl.Trim();

        public static string SettingsFilePath => FilePath;

        public static AppSettings Load()
        {
            try
            {
                if (File.Exists(FilePath))
                    return JsonSerializer.Deserialize<AppSettings>(File.ReadAllText(FilePath)) ?? new AppSettings();
            }
            catch { }
            return new AppSettings();
        }

        public void Save()
        {
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(FilePath)!);
                File.WriteAllText(FilePath, JsonSerializer.Serialize(this, new JsonSerializerOptions { WriteIndented = true }));
            }
            catch { }
        }
    }
}
