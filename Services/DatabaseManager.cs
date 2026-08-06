using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Office.Interop.Access.Dao;
using TPDSSDataManager.Models;

namespace TPDSSDataManager.Services
{
    public class DatabaseManager
    {
        private readonly string[] _tables = { "ТП ДСС(4рівень)", "ТП ДСС_123" };

        // Метод аналізу бази даних і побудови дерева
        public async Task<ObservableCollection<TreeNode>> LoadSspTreeAsync(string path)
        {
            var rootList = new ObservableCollection<TreeNode>();

            await Task.Run(() =>
            {
                DBEngine engine = new DBEngine();
                Database db = engine.OpenDatabase(path);

                string oldName = "04. Управління координації";
                string newName = "04. Управління координації процесу збирання даних";
                foreach (var tableName in _tables)
                {
                    try { db.Execute($"UPDATE [{tableName}] SET [Назва ССП] = '{newName}' WHERE [Назва ССП] = '{oldName}'"); } catch { }
                }

                var dict = new Dictionary<string, HashSet<string>>();

                foreach (var tableName in _tables)
                {
                    try
                    {
                        Recordset rs = db.OpenRecordset($"SELECT DISTINCT [Назва ССП], [Назва СП] FROM [{tableName}] WHERE [Назва ССП] IS NOT NULL");
                        while (!rs.EOF)
                        {
                            string? ssp = rs.Fields["Назва ССП"].Value?.ToString()?.Trim();
                            string? sp = "";

                            try { sp = rs.Fields["Назва СП"].Value?.ToString()?.Trim(); } catch { }

                            if (!string.IsNullOrEmpty(ssp))
                            {
                                if (!dict.ContainsKey(ssp)) dict[ssp] = new HashSet<string>();
                                if (!string.IsNullOrEmpty(sp)) dict[ssp].Add(sp);
                            }
                            rs.MoveNext();
                        }
                        rs.Close();
                    }
                    catch { }
                }
                db.Close();

                foreach (var kvp in dict.OrderBy(x => x.Key))
                {
                    var parentNode = new TreeNode { Name = kvp.Key };

                    if (kvp.Value.Count > 0 && !(kvp.Value.Count == 1 && kvp.Value.First() == kvp.Key))
                    {
                        foreach (var sp in kvp.Value.OrderBy(x => x))
                        {
                            parentNode.Children.Add(new TreeNode { Name = sp, Parent = parentNode });
                        }
                    }
                    rootList.Add(parentNode);
                }
            });

            return rootList;
        }

        // Метод розбивки (Split)
        public async Task SplitDatabasesAsync(string sourcePath, string outputDir, List<(string SspName, string? SpName, string Prefix)> tasksToRun, IProgress<string> progress)
        {
            await Task.Run(() =>
            {
                var logger = new SimpleLogger(outputDir);
                DBEngine engine = new DBEngine();

                for (int i = 0; i < tasksToRun.Count; i++)
                {
                    var task = tasksToRun[i];
                    string num = string.IsNullOrEmpty(task.Prefix) ? $"upd_{i}" : task.Prefix;
                    string newPath = Path.Combine(outputDir, $"pl_srv_{num}.accdb");

                    try
                    {
                        File.Copy(sourcePath, newPath, true);
                        FilterSspInFile(engine, newPath, task.SspName, task.SpName, logger);
                        progress?.Report($"Створено: pl_srv_{num}.accdb");
                    }
                    catch (Exception ex)
                    {
                        logger.LogError($"Split - {num}", ex.Message);
                        progress?.Report($"Помилка створення: pl_srv_{num}.accdb");
                    }
                }
            });
        }

        private void FilterSspInFile(DBEngine engine, string path, string sspName, string? spName, SimpleLogger logger)
        {
            Database db = engine.OpenDatabase(path);
            string cleanSsp = sspName.Replace("'", "''");

            foreach (var tableName in _tables)
            {
                try
                {
                    // Додано видалення пустих рядків (IS NULL) щоб вони не множилися
                    db.Execute($"DELETE FROM [{tableName}] WHERE [Назва ССП] <> '{cleanSsp}' OR [Назва ССП] IS NULL");

                    if (!string.IsNullOrEmpty(spName))
                    {
                        string cleanSp = spName.Replace("'", "''");
                        db.Execute($"DELETE FROM [{tableName}] WHERE [Назва СП] <> '{cleanSp}' OR [Назва СП] IS NULL");
                    }
                }
                catch (Exception ex)
                {
                    logger.LogError($"FilterSspInFile ({tableName})", ex.Message);
                }
            }
            db.Close();
        }

        // Метод об'єднання (Merge)
        public async Task MergeDatabasesAsync(List<string> mergeFiles, string resultPath, IProgress<string> progress, CancellationToken cancellationToken)
        {
            if (mergeFiles == null || mergeFiles.Count == 0) return;

            await Task.Run(() =>
            {
                string targetDir = Path.GetDirectoryName(resultPath) ?? string.Empty;
                var logger = new SimpleLogger(targetDir);
                DBEngine engine = new DBEngine();

                try
                {
                    cancellationToken.ThrowIfCancellationRequested();

                    progress?.Report("Створення базового файлу (шаблону)...");
                    File.Copy(mergeFiles[0], resultPath, true);
                    Database dbShell = engine.OpenDatabase(resultPath);
                    foreach (var tableName in _tables)
                    {
                        try { dbShell.Execute($"DELETE * FROM [{tableName}]"); }
                        catch (Exception ex) { logger.LogError($"Merge - Очищення таблиці {tableName}", ex.Message); }
                    }
                    dbShell.Close();
                }
                catch (OperationCanceledException)
                {
                    throw;
                }
                catch (Exception ex)
                {
                    logger.LogError("Merge - Створення базового файлу", ex.Message);
                    progress?.Report("Помилка створення базового файлу!");
                    return;
                }

                for (int i = 0; i < mergeFiles.Count; i++)
                {
                    cancellationToken.ThrowIfCancellationRequested();

                    string sourceFile = mergeFiles[i];
                    string fileName = Path.GetFileName(sourceFile);
                    progress?.Report($"Обробка: {fileName}");

                    Database? dbDst = null;
                    try
                    {
                        dbDst = engine.OpenDatabase(resultPath);

                        foreach (var tableName in _tables)
                        {
                            try
                            {
                                Recordset rsDstDef = dbDst.OpenRecordset($"SELECT * FROM [{tableName}] WHERE 1=0");

                                List<string> normalFields = new List<string>();
                                List<string> complexFields = new List<string>();
                                string pkName = "Ідентифікатор";

                                for (int f = 0; f < rsDstDef.Fields.Count; f++)
                                {
                                    Field fld = rsDstDef.Fields[f];
                                    if ((short)fld.Type >= 101)
                                        complexFields.Add(fld.Name);
                                    else
                                        normalFields.Add(fld.Name);
                                }
                                rsDstDef.Close();

                                if (!normalFields.Contains(pkName) && normalFields.Count > 0)
                                    pkName = normalFields.FirstOrDefault(f => f.Equals("Ідентифікатор", StringComparison.OrdinalIgnoreCase)) ?? normalFields[0];

                                // Крок А: Вставка звичайних полів
                                if (normalFields.Count > 0)
                                {
                                    string linkedTableName = $"Link_{Guid.NewGuid().ToString("N").Substring(0, 6)}";

                                    TableDef tdf = dbDst.CreateTableDef(linkedTableName);
                                    tdf.Connect = $";DATABASE={sourceFile}";
                                    tdf.SourceTableName = tableName;
                                    dbDst.TableDefs.Append(tdf);

                                    try
                                    {
                                        // Отримуємо фактичні поля зі зв'язаної таблиці (джерела)
                                        List<string> sourceFields = new List<string>();
                                        Recordset rsLinkDef = dbDst.OpenRecordset($"SELECT * FROM [{linkedTableName}] WHERE 1=0");
                                        for (int f = 0; f < rsLinkDef.Fields.Count; f++)
                                        {
                                            sourceFields.Add(rsLinkDef.Fields[f].Name);
                                        }
                                        rsLinkDef.Close();

                                        // Знаходимо спільні поля (які є і в шаблоні, і в поточному файлі)
                                        var commonFields = normalFields.Intersect(sourceFields, StringComparer.OrdinalIgnoreCase).ToList();

                                        if (commonFields.Count > 0)
                                        {
                                            string fieldsList = string.Join(", ", commonFields.Select(f => $"[{f}]"));

                                            // Перевіряємо наявність поля "Назва ССП" в ОБОХ таблицях
                                            bool hasSspDst = normalFields.Any(f => f.Equals("Назва ССП", StringComparison.OrdinalIgnoreCase));
                                            bool hasSspSrc = sourceFields.Any(f => f.Equals("Назва ССП", StringComparison.OrdinalIgnoreCase));

                                            string whereClause = (hasSspDst && hasSspSrc) ? " WHERE [Назва ССП] IS NOT NULL" : "";

                                            string sqlInsert = $"INSERT INTO [{tableName}] ({fieldsList}) SELECT {fieldsList} FROM [{linkedTableName}]{whereClause}";
                                            dbDst.Execute(sqlInsert, 128);
                                        }
                                    }
                                    finally
                                    {
                                        dbDst.TableDefs.Delete(linkedTableName);
                                    }
                                }

                                // Крок Б: Копіювання багатозначних полів (MVF)
                                if (complexFields.Count > 0)
                                {
                                    Database dbSrc = engine.OpenDatabase(sourceFile);

                                    // Отримуємо структуру таблиці-джерела
                                    List<string> srcAllFields = new List<string>();
                                    Recordset rsSrcDef = dbSrc.OpenRecordset($"SELECT * FROM [{tableName}] WHERE 1=0");
                                    for (int f = 0; f < rsSrcDef.Fields.Count; f++)
                                    {
                                        srcAllFields.Add(rsSrcDef.Fields[f].Name);
                                    }
                                    rsSrcDef.Close();

                                    // Перевіряємо, чи є первинний ключ в джерелі
                                    if (srcAllFields.Contains(pkName, StringComparer.OrdinalIgnoreCase))
                                    {
                                        bool hasSspSrc = srcAllFields.Any(f => f.Equals("Назва ССП", StringComparison.OrdinalIgnoreCase));
                                        string srcQuery = hasSspSrc
                                            ? $"SELECT * FROM [{tableName}] WHERE [Назва ССП] IS NOT NULL"
                                            : $"SELECT * FROM [{tableName}]";

                                        Recordset rsSrc = dbSrc.OpenRecordset(srcQuery);

                                        while (!rsSrc.EOF)
                                        {
                                            object pkValue = rsSrc.Fields[pkName].Value;
                                            if (pkValue != null)
                                            {
                                                string pkCondition = pkValue is string s
                                                    ? $"'{s.Replace("'", "''")}'"
                                                    : (pkValue is Guid g ? $"'{g}'" : pkValue.ToString());

                                                Recordset rsDst = dbDst.OpenRecordset($"SELECT * FROM [{tableName}] WHERE [{pkName}] = {pkCondition}");

                                                if (!rsDst.EOF)
                                                {
                                                    rsDst.Edit();
                                                    foreach (string cField in complexFields)
                                                    {
                                                        if (!srcAllFields.Contains(cField, StringComparer.OrdinalIgnoreCase))
                                                            continue;

                                                        Recordset2? childSrc = rsSrc.Fields[cField].Value as Recordset2;
                                                        Recordset2? childDst = rsDst.Fields[cField].Value as Recordset2;

                                                        if (childSrc != null && childDst != null)
                                                        {
                                                            if (!childDst.EOF)
                                                            {
                                                                childDst.MoveFirst();
                                                                while (!childDst.EOF)
                                                                {
                                                                    try { childDst.Delete(); } catch { }
                                                                    childDst.MoveNext();
                                                                }
                                                            }

                                                            if (!childSrc.EOF)
                                                            {
                                                                childSrc.MoveFirst();
                                                                while (!childSrc.EOF)
                                                                {
                                                                    childDst.AddNew();
                                                                    for (int c = 0; c < childSrc.Fields.Count; c++)
                                                                    {
                                                                        try { childDst.Fields[c].Value = childSrc.Fields[c].Value; }
                                                                        catch (Exception fieldEx) { logger.LogError($"Merge MVF Field ({tableName} -> {cField})", fieldEx.Message); }
                                                                    }
                                                                    childDst.Update();
                                                                    childSrc.MoveNext();
                                                                }
                                                            }
                                                        }
                                                    }
                                                    rsDst.Update();
                                                }
                                                rsDst.Close();
                                            }
                                            rsSrc.MoveNext();
                                        }
                                        rsSrc.Close();
                                    }
                                    dbSrc.Close();
                                }
                            }
                            catch (Exception ex)
                            {
                                logger.LogError($"Merge Table ({tableName}) in {fileName}", ex.Message);
                                progress?.Report($"Помилка у таблиці {tableName}. Див. лог.");
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        logger.LogError($"Merge File Access ({fileName})", ex.Message);
                    }
                    finally
                    {
                        dbDst?.Close();
                    }
                }

                progress?.Report("Склейка завершена успішно!");
            }, cancellationToken);
        }
    }
}