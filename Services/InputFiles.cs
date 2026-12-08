using SharpCompress.Archives;
using SharpCompress.Common;

namespace TPDSSDataManager.Services
{
    /// <summary>
    /// Збирає файли .accdb із перетягнутих файлів, папок та архівів (zip, rar, 7z).
    /// Архіви розпаковуються у тимчасову папку, яка видаляється при закритті програми.
    /// </summary>
    public static class InputFiles
    {
        private static readonly string[] ArchiveExt = { ".zip", ".rar", ".7z" };
        private static readonly string TempRoot = Path.Combine(Path.GetTempPath(), "TPDSSDataManager", Environment.ProcessId.ToString());

        /// <param name="SourcePath">Файл .accdb або архів, який додав користувач (для відновлення списку).</param>
        public record Found(string Path, string? ArchiveName, string SourcePath);

        public static bool IsSupported(string path)
        {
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
                        AddFile(f, files, errors);
                }
                else if (File.Exists(p))
                {
                    AddFile(p, files, errors);
                }
            }
            return (files, errors);
        });

        private static void AddFile(string path, List<Found> files, List<string> errors)
        {
            string ext = System.IO.Path.GetExtension(path).ToLowerInvariant();
            if (ext == ".accdb")
            {
                files.Add(new Found(path, null, path));
                return;
            }
            if (!ArchiveExt.Contains(ext)) return;

            try
            {
                string dir = System.IO.Path.Combine(TempRoot, Guid.NewGuid().ToString("N")[..8]);
                Directory.CreateDirectory(dir);
                ArchiveFactory.WriteToDirectory(path, dir, new ExtractionOptions { ExtractFullPath = true, Overwrite = true, PreserveFileTime = true });
                var inside = Directory.EnumerateFiles(dir, "*.accdb", SearchOption.AllDirectories).OrderBy(f => f).ToList();
                if (inside.Count == 0) errors.Add($"{System.IO.Path.GetFileName(path)}: в архіві немає файлів .accdb");
                foreach (var f in inside) files.Add(new Found(f, System.IO.Path.GetFileName(path), System.IO.Path.GetFullPath(path)));
            }
            catch (Exception ex)
            {
                errors.Add($"{System.IO.Path.GetFileName(path)}: не вдалося розпакувати ({ex.Message})");
            }
        }

        public static void CleanupTemp()
        {
            try { if (Directory.Exists(TempRoot)) Directory.Delete(TempRoot, true); } catch { }
        }
    }
}
