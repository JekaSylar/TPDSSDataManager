using System.Text;
using TPDSSDataManager.Models;

namespace TPDSSDataManager.Services
{
    /// <summary>
    /// Самоперевірка перед випуском версії: розбиває справжню вихідну базу, склеює незмінені файли (результат має
    /// збігтися з вихідною базою), склеює реальні заповнені файли в обох режимах і звіряє результат.
    /// Запуск: TPDSSDataManager.exe --selftest &lt;вихідна база&gt; [&lt;папка з файлами управлінь&gt;] [--out &lt;звіт.txt&gt;].
    /// Нічого не змінює: усі файли створюються в тимчасовій папці й видаляються.
    /// </summary>
    public static class SelfTest
    {
        public const string Switch = "--selftest";

        /// <returns>Код завершення: 0 — усе гаразд, 1 — є помилки перевірок, 2 — самоперевірка не змогла виконатися.</returns>
        public static async Task<int> RunAsync(string[] args)
        {
            var positional = new List<string>();
            string reportPath = Path.Combine(Path.GetTempPath(), "TPDSSDataManager_selftest.txt");
            for (int i = 0; i < args.Length; i++)
            {
                if (args[i].Equals(Switch, StringComparison.OrdinalIgnoreCase)) continue;
                if (args[i].Equals("--out", StringComparison.OrdinalIgnoreCase) && i + 1 < args.Length) { reportPath = args[++i]; continue; }
                positional.Add(args[i]);
            }

            var log = new StringBuilder();
            log.AppendLine($"САМОПЕРЕВІРКА {AppInfo.ProductName} {AppInfo.VersionText}   {DateTime.Now:dd.MM.yyyy HH:mm}");
            int code;
            var sw = System.Diagnostics.Stopwatch.StartNew();
            try
            {
                if (positional.Count == 0 || !File.Exists(positional[0]))
                    throw new ArgumentException($"Вкажіть вихідну базу: {Switch} <вихідна база.accdb> [<папка з файлами управлінь>] [--out <звіт.txt>]");
                var run = new Run(log);
                await run.ExecuteAsync(positional[0], positional.Count > 1 ? positional[1] : null);
                code = run.Failures == 0 ? 0 : 1;
                log.AppendLine();
                log.AppendLine(code == 0 ? "РЕЗУЛЬТАТ: ✅ усі перевірки пройдено" : $"РЕЗУЛЬТАТ: ❌ не пройдено перевірок: {run.Failures}");
            }
            catch (Exception ex)
            {
                code = 2;
                log.AppendLine();
                log.AppendLine("РЕЗУЛЬТАТ: ❌ самоперевірку перервано помилкою:");
                log.AppendLine(ex.ToString());
            }
            log.AppendLine($"Тривалість: {sw.Elapsed:mm\\:ss}");

            try { File.WriteAllText(reportPath, log.ToString(), new UTF8Encoding(true)); } catch { code = 2; }
            return code;
        }

        private sealed class Run(StringBuilder log)
        {
            public int Failures { get; private set; }
            private readonly CancellationToken _ct = CancellationToken.None;
            private static readonly IProgress<(double, string)> NoProgress = new Progress<(double, string)>();

            private void Check(bool ok, string what)
            {
                if (!ok) Failures++;
                log.AppendLine((ok ? "  ✓ " : "  ✗ ") + what);
            }

            private void Section(string title)
            {
                log.AppendLine();
                log.AppendLine(title);
            }

            public async Task ExecuteAsync(string original, string? piecesDir)
            {
                log.AppendLine($"Вихідна база: {original}");
                if (piecesDir != null) log.AppendLine($"Файли управлінь: {piecesDir}");

                string work = Path.Combine(InputFiles.TempRoot, "selftest_" + Guid.NewGuid().ToString("N")[..8]);
                Directory.CreateDirectory(work);
                try
                {
                    CheckNaming();
                    CheckMisassigned();
                    CheckLockDetection(original, work);
                    await CheckSplitAndUnchangedMergeAsync(original, work);
                    if (piecesDir != null) await CheckRealPiecesAsync(original, piecesDir, work);
                }
                finally
                {
                    Dao.ReleaseAll(null);
                    try { Directory.Delete(work, true); } catch { }
                }
            }

            private void CheckNaming()
            {
                Section("1. Імена файлів розбивки");
                var nodes = new List<TreeNode> { new() { Name = "17. Перше" }, new() { Name = "17. Друге" }, new() { Name = "Без номера" } };
                var names = SplitService.BuildTasks(nodes).Select(t => t.FileName).ToList();
                Check(names.SequenceEqual(new[] { "pl_srv_17.accdb", "pl_srv_17_2.accdb", "pl_srv_upd_3.accdb" }),
                    "однаковий номер ССП дає різні файли: " + string.Join(", ", names));
            }

            private void CheckMisassigned()
            {
                Section("2. Розпізнавання описки в «Назва ССП»");
                var bySsp = new Dictionary<string, Dictionary<string, int>>
                {
                    ["17. Департамент"] = new() { ["20. Головний спеціаліст"] = 1 },
                    ["1. Управління"] = new() { ["1. Управління"] = 30, ["20. Головний спеціаліст"] = 5 },
                    ["30. Мале управління"] = new() { ["30. Мале управління"] = 2 }
                };
                var found = Dao.FindMisassignedSsp(bySsp);
                Check(found.ContainsKey("17. Департамент"), "ССП з чужим СП визнано опискою");
                Check(!found.ContainsKey("30. Мале управління") && !found.ContainsKey("1. Управління"), "звичайні ССП (навіть малі) описками не визнано");
            }

            private void CheckLockDetection(string original, string work)
            {
                Section("3. Попередження «база відкрита в Access»");
                string copy = Path.Combine(work, "lock_test.accdb");
                File.Copy(original, copy);
                string lockFile = Path.ChangeExtension(copy, ".laccdb");
                Check(!Dao.IsOpenElsewhere(copy), "закрита база не вважається відкритою");
                File.WriteAllText(lockFile, "");
                Check(!Dao.IsOpenElsewhere(copy), "залишений після збою .laccdb не заважає");
                using (new FileStream(copy, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                    Check(Dao.IsOpenElsewhere(copy), "відкриту базу (є .laccdb і файл зайнятий) розпізнано");
                File.Delete(lockFile);
                File.Delete(copy);
            }

            private async Task CheckSplitAndUnchangedMergeAsync(string original, string work)
            {
                Section("4. Розбивка вихідної бази");
                var split = new SplitService();
                var info = await split.LoadStructureAsync(original);
                var skipped = info.Nodes.Where(n => n.IsChecked != true).ToList();
                foreach (var n in skipped) log.AppendLine($"  · не розбивається (описка у вихідній базі): {n.Name}, {n.RowCount} рядк.");
                var tasks = SplitService.BuildTasks(info.Nodes);
                string splitDir = Path.Combine(work, "split");
                Directory.CreateDirectory(splitDir);
                var created = await split.SplitAsync(original, splitDir, tasks, compact: false, zip: false, NoProgress, _ct);
                Check(created.Count == tasks.Count && created.Count > 0, $"створено файлів: {created.Count} з {tasks.Count}");
                Check(created.Select(Path.GetFileName).Distinct(StringComparer.OrdinalIgnoreCase).Count() == created.Count, "імена файлів не повторюються");
                Check(File.Exists(original), "вихідна база на місці");

                Section("5. Незмінені файли: аналіз і склейка мають дати вихідну базу");
                var merge = new MergeService();
                var pieces = created.Select(p => new PieceItem { FilePath = p, SourcePath = p }).ToList();
                var an = await merge.AnalyzeAsync(original, pieces, null, _ct);
                foreach (var a in an.Pieces) a.Item.Units = a.Units;
                var bad = an.Pieces.Where(a => !a.Include).ToList();
                Check(bad.Count == 0, "усі файли придатні до склейки" + (bad.Count > 0 ? ": " + string.Join("; ", bad.Select(a => $"{a.Item.FileName} — {a.Message}")) : ""));
                Check(an.Pieces.All(a => a.UnitCount == 1), "кожен файл містить рівно одне управління");
                Check(an.Pieces.All(a => a.ChangedTotal == 0), "змін не виявлено");
                Check(an.Pieces.All(a => a.ForeignRows == 0) && an.OriginalMismatch == null, "усі рядки збігаються з вихідною базою");
                var notCovered = an.Coverage.Where(c => c.IsExpected && !c.IsComplete).ToList();
                Check(notCovered.Count == 0, "кожен рядок кожного управління потрапив у файл" +
                                             (notCovered.Count > 0 ? ": бракує " + string.Join(", ", notCovered.Select(c => c.Ssp)) : ""));
                int rowsInPieces = an.Pieces.Sum(a => a.TotalRows);
                int rowsExpected = an.Coverage.Where(c => c.IsExpected).Sum(c => c.TotalRows);
                Check(rowsInPieces == rowsExpected, $"рядків у файлах {rowsInPieces}, очікувалось {rowsExpected} (жоден рядок не загубився і не задвоївся)");

                var review = await merge.ReviewAsync(original, pieces, _ct);
                Check(review.Changes.Count == 0, $"перегляд змін порожній ({review.Changes.Count})");

                var outcome = await merge.MergeAsync(original, pieces, Path.Combine(work, "unchanged.accdb"), NoProgress, _ct);
                Check(outcome.Verified, $"склейка збігається з вихідною базою (розбіжностей: {outcome.Mismatches})");
                Check(outcome.NewRows == 0 && outcome.SkippedForeignEdits == 0, $"нових рядків {outcome.NewRows}, відкинутих правок {outcome.SkippedForeignEdits}");
                log.AppendLine($"  · оновлено рядків: {outcome.UpdatedRows}, прибрано пробілів: {outcome.TrimmedValues}");
            }

            private async Task CheckRealPiecesAsync(string original, string piecesDir, string work)
            {
                Section("6. Реальні заповнені файли");
                var (found, errors) = await InputFiles.CollectAsync(new[] { piecesDir });
                foreach (var e in errors) log.AppendLine("  · не додано: " + e);
                var pieces = found.Select(f => new PieceItem { FilePath = f.Path, ArchiveName = f.ArchiveName, SourcePath = f.SourcePath })
                    .OrderBy(p => p.FileName, NaturalComparer.Instance).ToList();
                Check(pieces.Count > 0, $"знайдено файлів: {pieces.Count}");
                if (pieces.Count == 0) return;

                var merge = new MergeService { OnlyEditableFields = true };
                var an = await merge.AnalyzeAsync(original, pieces, null, _ct);
                foreach (var a in an.Pieces) a.Item.Units = a.Units;
                foreach (var a in an.Pieces)
                    log.AppendLine($"  · {a.Item.DisplayName,-34} {a.Status,-8} змінено {a.ChangedText,-10} {a.Units}" +
                                   (a.Problems.Count > 0 ? "  — " + string.Join(" | ", a.Problems) : ""));
                Check(an.OriginalMismatch == null, "файли збігаються з вихідною базою");
                var included = an.Pieces.Where(a => a.Include).Select(a => a.Item).ToList();
                Check(included.Count > 0, $"до склейки: {included.Count} з {pieces.Count}");
                if (included.Count == 0) return;

                var review = await merge.ReviewAsync(original, included, _ct);
                int foreign = review.Changes.Count(c => c.IsForeign);
                log.AppendLine($"  · змін «було → стало»: {review.Changes.Count}, з них у полях, які управління не заповнює: {foreign}");
                foreach (var g in review.Changes.Where(c => c.Kind == MergeService.KindChanged).GroupBy(c => c.Field).OrderByDescending(g => g.Count()))
                    log.AppendLine($"      {g.Count(),6}  {g.Key}");

                foreach (bool onlyEditable in new[] { true, false })
                {
                    merge.OnlyEditableFields = onlyEditable;
                    string mode = onlyEditable ? "захист увімкнено" : "захист вимкнено";
                    var outcome = await merge.MergeAsync(original, included, Path.Combine(work, $"real_{onlyEditable}.accdb"), NoProgress, _ct);
                    Check(outcome.Verified, $"склейка ({mode}): перевірка пройдена (розбіжностей: {outcome.Mismatches})");
                    log.AppendLine($"  · {mode}: оновлено {outcome.UpdatedRows}, багатозначних {outcome.ComplexEdits}, нових {outcome.NewRows}, " +
                                   $"відкинуто правок {outcome.SkippedForeignEdits}, прибрано пробілів {outcome.TrimmedValues}, {outcome.Duration:mm\\:ss}");
                    if (onlyEditable) Check(outcome.SkippedForeignEdits == foreign - review.Changes.Count(c => c.IsForeign && c.IsApplied),
                        "кількість відкинутих правок збігається з переглядом змін");
                }
            }
        }
    }
}
