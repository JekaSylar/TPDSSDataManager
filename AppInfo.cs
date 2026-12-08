using System.Reflection;

namespace TPDSSDataManager
{
    /// <summary>Відомості про програму, що показуються в розділі «Про програму».</summary>
    public static class AppInfo
    {
        public const string ProductName = "ТП ДСС: розбивка та склейка";
        public const string Organization = "ГУС у Донецькій області";

        // ПІБ розробника для розділу «Про програму»
        public const string Developer = "Ковбаса Євген Борисович";

        /// <summary>
        /// Адреса файлу update.json на хостингу з описом останньої версії.
        /// Порожній рядок — перевірку оновлень вимкнено.
        /// Можна перевизначити без перезбирання: поле UpdateUrl у %AppData%\TPDSSDataManager\settings.json.
        /// </summary>
        public const string DefaultUpdateUrl = "https://soft.donetskstat.gov.ua/tpdss/update.json";

        /// <summary>Версія береться з TPDSSDataManager.csproj (&lt;Version&gt;).</summary>
        public static Version Version { get; } = Assembly.GetExecutingAssembly().GetName().Version ?? new Version(0, 0, 0);

        public static string VersionText => $"{Version.Major}.{Version.Minor}.{Version.Build}";
    }
}
