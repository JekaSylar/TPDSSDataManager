using System.IO.Compression;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Access.Dao;
using TPDSSDataManager.Models;

namespace TPDSSDataManager.Services
{
    public record SplitTask(string SspName, string? SpName, string FileName);

    public record SourceInfo(List<TreeNode> Nodes, Dictionary<string, int> TableRows);

    /// <summary>
    /// Розбивка вихідної бази на окремі файли для кожного управління (ССП) або підрозділу (СП).
    /// Вихідний файл відкривається лише для читання і ніколи не змінюється.
    /// </summary>
    public class SplitService
    {
        private static string NormalizeSsp(string ssp) =>
            ssp == Dao.LegacySspName ? Dao.ActualSspName : ssp;

        public Task<SourceInfo> LoadStructureAsync(string path) => Task.Run(() =>
        {
            DBEngine engine = Dao.CreateEngine();
            Database? db = null;
            try
            {
                db = Dao.OpenReadOnly(engine, path);
                var counts = new Dictionary<string, Dictionary<string, int>>();
                var tableRows = new Dictionary<string, int>();
                int found = 0;

                foreach (var table in Dao.DataTables)
                {
                    if (!Dao.TableExists(db, table)) continue;
                    found++;
                    tableRows[table] = Convert.ToInt32(Dao.Scalar(db, $"SELECT COUNT(*) FROM [{table}]") ?? 0);

                    var (scalar, _) = Dao.GetFields(db, table);
                    bool hasSp = scalar.Contains(Dao.SpField, StringComparer.OrdinalIgnoreCase);
                    string sql = hasSp
                        ? $"SELECT [{Dao.SspField}], [{Dao.SpField}], COUNT(*) FROM [{table}] WHERE [{Dao.SspField}] IS NOT NULL GROUP BY [{Dao.SspField}], [{Dao.SpField}]"
                        : $"SELECT [{Dao.SspField}], '', COUNT(*) FROM [{table}] WHERE [{Dao.SspField}] IS NOT NULL GROUP BY [{Dao.SspField}]";

                    foreach (var row in Dao.ReadRows(db, sql))
                    {
                        string ssp = NormalizeSsp(Dao.Norm(row[0]));
                        string sp = Dao.Norm(row[1]);
                        if (ssp.Length == 0) continue;
                        if (!counts.TryGetValue(ssp, out var spMap)) counts[ssp] = spMap = new Dictionary<string, int>();
                        spMap[sp] = spMap.GetValueOrDefault(sp) + Convert.ToInt32(row[2]);
                    }
                }

                if (found == 0)
                    throw new InvalidOperationException("У файлі немає таблиць «" + string.Join("», «", Dao.DataTables) + "». Можливо, обрано не той файл.");

                var misassigned = Dao.FindMisassignedSsp(counts);
                var nodes = new List<TreeNode>();
                foreach (var (ssp, spMap) in counts.OrderBy(x => x.Key, StringComparer.CurrentCulture))
                {
                    var parent = new TreeNode { Name = ssp, RowCount = spMap.Values.Sum() };
                    if (misassigned.TryGetValue(ssp, out var sps))
                    {
                        // Описка у вихідній базі — такого управління немає, файл для нього нікому надсилати
                        parent.Warning = $"⚠ Схоже на описку у вихідній базі: підрозділ (СП) {sps} належить іншому управлінню. " +
                                         "Тому прапорець знято: файл для нього нікому не потрібен, а рядок при склейці залишиться як є. Краще виправте «Назва ССП» у вихідній базі.";
                        parent.IsChecked = false;
                    }
                    var children = spMap.Where(x => x.Key.Length > 0 && x.Key != ssp).OrderBy(x => x.Key, StringComparer.CurrentCulture).ToList();
                    if (children.Count > 1)
                        foreach (var (sp, n) in children)
                            parent.Children.Add(new TreeNode { Name = sp, RowCount = n, Parent = parent });
                    nodes.Add(parent);
                }
                return new SourceInfo(nodes, tableRows);
            }
            finally
            {
                try { db?.Close(); } catch { }
                Dao.ReleaseAll(engine);
            }
        });

        /// <summary>Формує список завдань з відмічених вузлів дерева з унікальними іменами файлів.</summary>
        public static List<SplitTask> BuildTasks(IEnumerable<TreeNode> nodes)
        {
            var raw = new List<(string Ssp, string? Sp, string Label)>();
            foreach (var parent in nodes)
            {
                if (parent.IsChecked == true)
                    raw.Add((parent.Name, null, parent.Name));
                else if (parent.IsChecked == null)
                    foreach (var child in parent.Children.Where(c => c.IsChecked == true))
                        raw.Add((parent.Name, child.Name, child.Name));
            }

            var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var tasks = new List<SplitTask>();
            int n = 0;
            foreach (var (ssp, sp, label) in raw)
            {
                n++;
                string prefix = Regex.Match(label, @"^\d+(?:\.\d+)?").Value;
                if (prefix.Length == 0) prefix = $"upd_{n}";
                // Якщо номер повторюється (наприклад, два ССП з номером 17) — додаємо суфікс,
                // щоб файли не перезаписували один одного
                string name = $"pl_srv_{prefix}.accdb";
                for (int k = 2; !used.Add(name); k++) name = $"pl_srv_{prefix}_{k}.accdb";
                tasks.Add(new SplitTask(ssp, sp, name));
            }
            return tasks;
        }

        public Task<List<string>> SplitAsync(string sourcePath, string outputDir, List<SplitTask> tasks, bool compact, bool zip,
            IProgress<(double Percent, string Text)> progress, CancellationToken ct) => Task.Run(() =>
        {
            var created = new List<string>();
            var logger = new SimpleLogger(outputDir);
            DBEngine engine = Dao.CreateEngine();
            try
            {
                for (int i = 0; i < tasks.Count; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    var task = tasks[i];
                    string target = Path.Combine(outputDir, task.FileName);
                    progress.Report((100.0 * i / tasks.Count, $"Створення {task.FileName} ({i + 1} з {tasks.Count})"));

                    if (Path.GetFullPath(target).Equals(Path.GetFullPath(sourcePath), StringComparison.OrdinalIgnoreCase))
                        throw new InvalidOperationException("Папка збереження збігається з вихідним файлом. Оберіть іншу папку.");

                    File.Copy(sourcePath, target, true);
                    Database db = Dao.OpenExclusive(engine, target);
                    try
                    {
                        foreach (var table in Dao.DataTables)
                        {
                            if (!Dao.TableExists(db, table)) continue;
                            db.Execute($"UPDATE [{table}] SET [{Dao.SspField}] = {Dao.Q(Dao.ActualSspName)} WHERE [{Dao.SspField}] = {Dao.Q(Dao.LegacySspName)}", Dao.FailOnError);
                            db.Execute($"DELETE FROM [{table}] WHERE [{Dao.SspField}] IS NULL OR [{Dao.SspField}] <> {Dao.Q(task.SspName)}", Dao.FailOnError);
                            if (task.SpName != null)
                                db.Execute($"DELETE FROM [{table}] WHERE [{Dao.SpField}] IS NULL OR [{Dao.SpField}] <> {Dao.Q(task.SpName)}", Dao.FailOnError);
                        }
                    }
                    finally { db.Close(); }

                    if (compact)
                    {
                        progress.Report((100.0 * (i + 0.5) / tasks.Count, $"Стиснення {task.FileName} ({i + 1} з {tasks.Count})"));
                        try { Dao.Compact(engine, target); }
                        catch (Exception ex) { logger.LogError($"Стиснення {task.FileName}", ex.Message); }
                    }
                    if (zip)
                    {
                        progress.Report((100.0 * (i + 0.8) / tasks.Count, $"Пакування {task.FileName} у zip ({i + 1} з {tasks.Count})"));
                        string zipPath = Path.ChangeExtension(target, ".zip");
                        if (File.Exists(zipPath)) File.Delete(zipPath);
                        using (var archive = System.IO.Compression.ZipFile.Open(zipPath, System.IO.Compression.ZipArchiveMode.Create))
                            archive.CreateEntryFromFile(target, task.FileName, System.IO.Compression.CompressionLevel.Optimal);
                    }
                    created.Add(target);
                }
                progress.Report((100, $"Створено файлів: {created.Count}"));
                return created;
            }
            catch (Exception ex) when (ex is not OperationCanceledException)
            {
                logger.LogError("Розбивка", ex.ToString());
                throw;
            }
            finally
            {
                Dao.ReleaseAll(engine);
            }
        }, ct);
    }
}
