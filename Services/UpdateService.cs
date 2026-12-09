using System.Diagnostics;
using System.Net.Http;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace TPDSSDataManager.Services
{
    /// <summary>Опис останньої версії у файлі update.json на хостингу.</summary>
    public class UpdateManifest
    {
        [JsonPropertyName("version")] public string Version { get; set; } = "";
        [JsonPropertyName("url")] public string Url { get; set; } = "";
        [JsonPropertyName("sha256")] public string? Sha256 { get; set; }
        [JsonPropertyName("notes")] public string? Notes { get; set; }
        [JsonPropertyName("mandatory")] public bool Mandatory { get; set; }

        public Version? ParsedVersion => System.Version.TryParse(Version, out var v) ? v : null;
    }

    /// <summary>Сервер оновлень недоступний або віддав не update.json — не помилка програми.</summary>
    public class UpdateUnavailableException : Exception
    {
        public UpdateUnavailableException(string message, Exception? inner = null) : base(message, inner) { }
    }

    /// <summary>
    /// Оновлення «по повітрю»: читає update.json з хостингу, порівнює версію,
    /// завантажує інсталятор, перевіряє контрольну суму SHA-256 і запускає тихе встановлення.
    /// </summary>
    public class UpdateService
    {
        private static readonly HttpClient Http = new() { Timeout = TimeSpan.FromMinutes(10) };

        static UpdateService()
        {
            Http.DefaultRequestHeaders.UserAgent.ParseAdd($"TPDSSDataManager/{AppInfo.VersionText}");
        }

        public string Url { get; }
        public bool IsConfigured => Uri.TryCreate(Url, UriKind.Absolute, out var u) && (u.Scheme == Uri.UriSchemeHttps || u.Scheme == Uri.UriSchemeHttp);

        public UpdateService(string? url) => Url = (url ?? "").Trim();

        /// <summary>
        /// Повертає опис нової версії або null, якщо встановлено актуальну.
        /// Якщо сервер не відповідає чи віддає не те, кидає <see cref="UpdateUnavailableException"/> —
        /// програма просто працює далі без оновлення.
        /// </summary>
        public async Task<UpdateManifest?> CheckAsync(CancellationToken ct = default)
        {
            if (!IsConfigured) throw new InvalidOperationException("Адресу сервера оновлень не налаштовано.");

            // Параметр проти кешування на хостингу
            string url = Url + (Url.Contains('?') ? "&" : "?") + "t=" + DateTime.UtcNow.Ticks;
            using var cts = CancellationTokenSource.CreateLinkedTokenSource(ct);
            cts.CancelAfter(TimeSpan.FromSeconds(15));
            string json;
            try
            {
                json = await Http.GetStringAsync(url, cts.Token);
            }
            catch (OperationCanceledException) when (!ct.IsCancellationRequested)
            {
                throw new UpdateUnavailableException("сервер оновлень не відповідає");
            }
            catch (HttpRequestException ex)
            {
                throw new UpdateUnavailableException("сервер оновлень недоступний" + (ex.StatusCode != null ? $" (код {(int)ex.StatusCode})" : ""), ex);
            }

            // Сервер на неіснуючі файли повертає порожню HTML-сторінку з кодом 200
            if (!json.TrimStart().StartsWith('{'))
                throw new UpdateUnavailableException("на сервері ще немає файлу update.json");

            UpdateManifest? manifest;
            try { manifest = JsonSerializer.Deserialize<UpdateManifest>(json); }
            catch (JsonException ex) { throw new UpdateUnavailableException("файл update.json пошкоджено", ex); }
            if (manifest == null) throw new UpdateUnavailableException("порожній файл update.json");
            var remote = manifest.ParsedVersion ?? throw new InvalidDataException($"Невірний номер версії в update.json: «{manifest.Version}».");
            if (string.IsNullOrWhiteSpace(manifest.Url)) throw new InvalidDataException("В update.json не вказано посилання на інсталятор (url).");

            var current = AppInfo.Version;
            return Normalize(remote) > Normalize(current) ? manifest : null;
        }

        private static Version Normalize(Version v) => new(v.Major, v.Minor, Math.Max(v.Build, 0), Math.Max(v.Revision, 0));

        /// <summary>Завантажує інсталятор у тимчасову папку та перевіряє контрольну суму.</summary>
        public async Task<string> DownloadAsync(UpdateManifest manifest, IProgress<(double Percent, string Text)> progress, CancellationToken ct)
        {
            var baseUri = new Uri(Url);
            var fileUri = new Uri(baseUri, manifest.Url); // підтримує як повну, так і відносну адресу
            string dir = Path.Combine(Path.GetTempPath(), "TPDSSDataManager_update");
            Directory.CreateDirectory(dir);
            string fileName = Path.GetFileName(fileUri.LocalPath);
            if (string.IsNullOrWhiteSpace(fileName) || !fileName.EndsWith(".exe", StringComparison.OrdinalIgnoreCase))
                fileName = $"TPDSSDataManagerSetup_{manifest.Version}.exe";
            string target = Path.Combine(dir, fileName);

            HttpResponseMessage response;
            try
            {
                response = await Http.GetAsync(fileUri, HttpCompletionOption.ResponseHeadersRead, ct);
            }
            catch (HttpRequestException ex)
            {
                throw new UpdateUnavailableException("сервер оновлень недоступний", ex);
            }
            using (response)
            {
                if (!response.IsSuccessStatusCode)
                    throw new UpdateUnavailableException(
                        $"на сервері немає файлу {Path.GetFileName(fileUri.LocalPath)} (код {(int)response.StatusCode})");
                long? total = response.Content.Headers.ContentLength;
                await using var src = await response.Content.ReadAsStreamAsync(ct);
                await using var dst = File.Create(target);
                var buffer = new byte[81920];
                long done = 0;
                int read;
                while ((read = await src.ReadAsync(buffer, ct)) > 0)
                {
                    await dst.WriteAsync(buffer.AsMemory(0, read), ct);
                    done += read;
                    double pct = total > 0 ? 100.0 * done / total.Value : 0;
                    progress.Report((pct, $"Завантаження оновлення {manifest.Version}: {done / 1048576.0:0.0} МБ" +
                                          (total > 0 ? $" з {total.Value / 1048576.0:0.0} МБ" : "")));
                }
            }

            // Захист від порожньої HTML-сторінки замість інсталятора: exe починається з «MZ»
            bool isExe;
            await using (var fs = File.OpenRead(target))
                isExe = fs.Length > 1024 && fs.ReadByte() == 'M' && fs.ReadByte() == 'Z';
            if (!isExe)
            {
                try { File.Delete(target); } catch { }
                throw new InvalidDataException($"Сервер повернув не інсталятор. Перевірте, що файл {Path.GetFileName(fileUri.LocalPath)} лежить поруч з update.json.");
            }

            if (!string.IsNullOrWhiteSpace(manifest.Sha256))
            {
                progress.Report((100, "Перевірка цілісності файлу..."));
                string actual;
                await using (var fs = File.OpenRead(target))
                    actual = Convert.ToHexString(await SHA256.HashDataAsync(fs, ct));
                if (!actual.Equals(manifest.Sha256.Trim(), StringComparison.OrdinalIgnoreCase))
                {
                    try { File.Delete(target); } catch { }
                    throw new InvalidDataException("Контрольна сума завантаженого файлу не збігається з update.json. Оновлення скасовано.");
                }
            }
            return target;
        }

        /// <summary>Запускає інсталятор у тихому режимі; після встановлення він сам запустить нову версію.</summary>
        public static void RunInstaller(string installerPath)
        {
            Process.Start(new ProcessStartInfo(installerPath)
            {
                Arguments = "/SILENT /SUPPRESSMSGBOXES /NORESTART /CLOSEAPPLICATIONS",
                UseShellExecute = true // дозволяє запит прав адміністратора (UAC)
            });
        }
    }
}
