using System.Text;
using SharpCompress.Archives;
using SharpCompress.Common;
using SharpCompress.Readers;

namespace TPDSSDataManager.Services
{
    /// <summary>
    /// Збирає файли .accdb із перетягнутих файлів, папок та архівів (zip, rar, 7z, у т.ч. вкладених).
    /// Назви файлів можуть бути будь-якими: що це за файл, програма визначає за вмістом.
    /// Архіви розпаковуються у тимчасову папку, яка видаляється при закритті програми.
    /// </summary>
    public static class InputFiles
    {
        private static readonly string[] ArchiveExt = { ".zip", ".rar", ".7z" };
        public static readonly string TempRoot = Path.Combine(Path.GetTempPath(), "TPDSSDataManager", Environment.ProcessId.ToString());

        private static Encoding ZipNamesEncoding
        {
            get
            {
                try { return Encoding.GetEncoding(System.Globalization.CultureInfo.CurrentCulture.TextInfo.OEMCodePage); }
                catch { return Encoding.GetEncoding(866); }
            }
        }

        /// <summary>Наскільки глибоко розпаковувати архіви в архівах.</summary>
        private const int MaxArchiveDepth = 3;

        static InputFiles()
        {
            // Провідник Windows («Надіслати → Стиснена папка») записує кириличні імена в zip у OEM-кодуванні системи (зазвичай 866)
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        }

        /// <param name="SourcePath">Файл .accdb або архів, який додав користувач (для відновлення списку).</param>
        public record Found(string Path, string? ArchiveName, string SourcePath);

        public static bool IsSupported(string path)
        {
            string name = System.IO.Path.GetFileName(path);
            // ~файл — тимчасовий файл Access/Office чи незавершеної склейки
            if (name.StartsWith('~') || name.StartsWith(".~")) return false;
            string ext = System.IO.Path.GetExtension(path).ToLowerInvariant();
            return ext == ".accdb" || ArchiveExt.Contains(ext);
        }

        public static Task<(List<Found> Files, List<string> Errors)> CollectAsync(IEnumerable<string> paths) => Task.Run(() =>
        {
            var files = new List<Found>();
            var errors = new List<string>();
            foreach (var p in paths)
            {
                if (Directory.Exists(p))
                {
                    foreach (var f in Directory.EnumerateFiles(p, "*", SearchOption.AllDirectories).Where(IsSupported).OrderBy(f => f))
                        AddFile(f, null, System.IO.Path.GetFullPath(f), 0, files, errors);
                }
                else if (File.Exists(p))
                {
                    AddFile(p, null, System.IO.Path.GetFullPath(p), 0, files, errors);
                }
            }
            return (files, errors);
        });

        private static void AddFile(string path, string? archiveName, string sourcePath, int depth, List<Found> files, List<string> errors)
        {
            string ext = System.IO.Path.GetExtension(path).ToLowerInvariant();
            if (ext == ".accdb")
            {
                files.Add(new Found(path, archiveName, sourcePath));
                return;
            }
            if (!ArchiveExt.Contains(ext) || depth >= MaxArchiveDepth) return;

            string shown = archiveName ?? System.IO.Path.GetFileName(path);
            try
            {
                string dir = System.IO.Path.Combine(TempRoot, Guid.NewGuid().ToString("N")[..8]);
                Directory.CreateDirectory(dir);
                var readerOptions = new ReaderOptions { ArchiveEncoding = new ArchiveEncoding { Default = ZipNamesEncoding } };
                using (var archive = ArchiveFactory.OpenArchive(path, readerOptions))
                    archive.WriteToDirectory(dir, new ExtractionOptions { ExtractFullPath = true, Overwrite = true, PreserveFileTime = true });

                var inside = Directory.EnumerateFiles(dir, "*", SearchOption.AllDirectories).Where(IsSupported).OrderBy(f => f).ToList();
                if (inside.Count == 0) errors.Add($"{shown}: в архіві немає файлів .accdb");
                foreach (var f in inside) AddFile(f, shown, sourcePath, depth + 1, files, errors);
            }
            catch (Exception ex)
            {
                errors.Add($"{shown}: не вдалося розпакувати ({ex.Message})");
            }
        }

        public static void CleanupTemp()
        {
            try { if (Directory.Exists(TempRoot)) Directory.Delete(TempRoot, true); } catch { }
        }
    }
}
