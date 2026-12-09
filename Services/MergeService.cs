using System.Diagnostics;
using System.Text;
using Microsoft.Office.Interop.Access.Dao;
using TPDSSDataManager.Models;

namespace TPDSSDataManager.Services
{
    /// <summary>Результат аналізу одного файлу від управління.</summary>
    public class PieceAnalysis
    {
        public PieceItem Item { get; init; } = null!;
        public PieceStatus Status { get; set; } = PieceStatus.Ok;
        public bool Include { get; set; } = true;
        public string Units { get; set; } = "";
        public string RowsText { get; set; } = "";
        public string ChangedText { get; set; } = "";
        public List<string> Problems { get; } = new();
        public List<string> Notes { get; } = new();
        public string Message => Problems.Count > 0 ? Problems[0] : Notes.Count > 0 ? Notes[0] : "Готовий до склейки";
        public string Details => string.Join(Environment.NewLine, Problems.Concat(Notes));
        public int ChangedTotal { get; set; }
        /// <summary>Скільки різних ССП у файлі. Файл управління містить один (рідко два) ССП, повна база — десятки.</summary>
        public int UnitCount { get; set; }
        public int TotalRows { get; set; }
        /// <summary>Рядки, яких немає у вихідній базі або в яких інші ССП/СП, — ознака не тієї вихідної бази.</summary>
        public int ForeignRows { get; set; }
        public int CheckedRows { get; set; }
        public bool MostlyForeign => ForeignRows >= 5 && ForeignRows * 2 > CheckedRows;
        /// <summary>Повна база (вихідна чи склеєна), а не файл управління — розпізнається за вмістом, не за назвою.</summary>
        public bool LooksLikeFullBase => UnitCount > MergeService.MaxUnitsPerPiece;
    }

    public class AnalysisResult
    {
        public List<PieceAnalysis> Pieces { get; } = new();
        public List<CoverageItem> Coverage { get; } = new();
        public Dictionary<string, int> OriginalRows { get; } = new();
        public bool CanMerge => Pieces.Any(p => p.Include);

        /// <summary>
        /// Якщо вихідну базу не обрано, а серед доданих файлів є повна база — це, найімовірніше, вона
        /// (назва файлу може бути будь-якою).
        /// </summary>
        public PieceItem? OriginalCandidate { get; set; }

        /// <summary>
        /// Не null, якщо файли управлінь помітно не збігаються з обраною вихідною базою
        /// (обрано базу іншого місяця чи взагалі іншу).
        /// </summary>
        public string? OriginalMismatch { get; set; }
    }

    public class MergeOutcome
    {
        public string ResultPath { get; init; } = "";
        public string ReportPath { get; set; } = "";
        public int UpdatedRows { get; set; }
        public int NewRows { get; set; }
        public int ComplexEdits { get; set; }
        public int Mismatches { get; set; }
        /// <summary>Змін у полях, які управління не заповнює, що не перенесено (захист увімкнено).</summary>
        public int SkippedForeignEdits { get; set; }
        /// <summary>Значень, у яких прибрано пробіли на початку чи в кінці.</summary>
        public int TrimmedValues { get; set; }
        public bool OnlyEditableFields { get; set; }
        public TimeSpan Duration { get; set; }
        public List<string> Warnings { get; } = new();
        public bool Verified => Mismatches == 0;
    }

    /// <summary>
    /// Склейка: копія вихідної бази (до розбивки) + накладання змін, які внесли управління,
    /// за ключем [Ідентифікатор]. Структура, усі інші таблиці, порядок рядків та рядки
    /// управлінь, що не надіслали файл, залишаються такими ж, як у вихідній базі.
    /// </summary>
    public class MergeService
    {
        private readonly Dictionary<string, Dictionary<string, TableSnapshot>> _cache = new(StringComparer.OrdinalIgnoreCase);
        private readonly SemaphoreSlim _lock = new(1, 1);

        private static string CacheKey(string path)
        {
            var fi = new FileInfo(path);
            return $"{fi.FullName}|{fi.Length}|{fi.LastWriteTimeUtc.Ticks}";
        }

        private Dictionary<string, TableSnapshot> GetSnapshots(DBEngine engine, string path, CancellationToken ct)
        {
            string key = CacheKey(path);
            if (_cache.TryGetValue(key, out var cached)) return cached;
            Database db = Dao.OpenReadOnly(engine, path);
            try
            {
                var map = Dao.DataTables.ToDictionary(t => t, t => TableSnapshot.Load(db, t, ct));
                _cache[key] = map;
                return map;
            }
            finally { db.Close(); }
        }

        /// <summary>
        /// Файл управління містить один ССП (у старих версіях через збіг номерів траплялося два).
        /// Більше — це вже повна база, а не файл управління.
        /// </summary>
        public const int MaxUnitsPerPiece = 3;

        /// <summary>
        /// Захист від випадкових правок: у наявні рядки переносяться лише поля, які заповнюють управління
        /// (<see cref="Dao.EditableFields"/>). Нові рядки додаються повністю.
        /// </summary>
        public bool OnlyEditableFields { get; set; } = true;

        /// <summary>Звичайні поля, що переносяться з файлу управління в наявні рядки.</summary>
        private static List<string> CopiedScalar(TableSnapshot o, TableSnapshot p, bool onlyEditable) =>
            o.ScalarFields.Where(f => !f.Equals(Dao.PkField, StringComparison.OrdinalIgnoreCase) && p.IndexOf(f) >= 0 &&
                                      Dao.IsCopied(f, onlyEditable)).ToList();

        /// <summary>Багатозначні поля, що переносяться з файлу управління в наявні рядки.</summary>
        private static List<string> CopiedComplex(TableSnapshot o, TableSnapshot p, bool onlyEditable) =>
            o.ComplexFields.Where(f => p.ComplexFields.Contains(f, StringComparer.OrdinalIgnoreCase) && Dao.IsCopied(f, onlyEditable)).ToList();

        private static string NormSsp(string s) => s == Dao.LegacySspName ? Dao.ActualSspName : s;

        // ------------------------------------------------------------------ АНАЛІЗ

        public async Task<AnalysisResult> AnalyzeAsync(string? originalPath, IReadOnlyList<PieceItem> pieces,
            IProgress<(double Percent, string Text)>? progress, CancellationToken ct)
        {
            await _lock.WaitAsync(ct);
            try
            {
                return await Task.Run(() => Analyze(originalPath, pieces, progress, ct), ct);
            }
            finally { _lock.Release(); }
        }

        private AnalysisResult Analyze(string? originalPath, IReadOnlyList<PieceItem> pieces,
            IProgress<(double Percent, string Text)>? progress, CancellationToken ct)
        {
            var result = new AnalysisResult();
            DBEngine engine = Dao.CreateEngine();
            try
            {
                Dictionary<string, TableSnapshot>? orig = null;
                if (originalPath != null)
                {
                    progress?.Report((0, "Читання вихідної бази..."));
                    orig = GetSnapshots(engine, originalPath, ct);
                    foreach (var (t, s) in orig) result.OriginalRows[t] = s.Rows.Count;
                }

                // 1. Аналіз кожного файлу окремо
                var snaps = new Dictionary<PieceItem, Dictionary<string, TableSnapshot>>();
                for (int i = 0; i < pieces.Count; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    var item = pieces[i];
                    progress?.Report((100.0 * (i + 1) / (pieces.Count + 1), $"Аналіз {item.FileName} ({i + 1} з {pieces.Count})"));
                    var a = new PieceAnalysis { Item = item, Include = item.IsIncluded };
                    result.Pieces.Add(a);
                    try
                    {
                        if (originalPath != null && Path.GetFullPath(item.FilePath).Equals(Path.GetFullPath(originalPath), StringComparison.OrdinalIgnoreCase))
                        {
                            Fail(a, "Це вихідна база, а не файл від управління");
                            continue;
                        }
                        var ps = GetSnapshots(engine, item.FilePath, ct);
                        snaps[item] = ps;
                        AnalyzePiece(a, ps, orig, OnlyEditableFields);
                    }
                    catch (OperationCanceledException) { throw; }
                    catch (Exception ex)
                    {
                        Fail(a, "Не вдалося прочитати файл: " + ex.Message);
                    }
                }

                // 2. Конфлікти: одні й ті самі рядки в кількох файлах — залишаємо новіший файл
                if (orig != null)
                {
                    var claimed = Dao.DataTables.ToDictionary(t => t, _ => new Dictionary<int, PieceItem>());
                    var candidates = result.Pieces.Where(p => p.Status != PieceStatus.Error && snaps.ContainsKey(p.Item))
                        .OrderByDescending(p => p.Include).ThenByDescending(p => p.Item.FileTime).ToList();
                    foreach (var a in candidates)
                    {
                        PieceItem? other = null;
                        foreach (var t in Dao.DataTables)
                        {
                            foreach (var id in snaps[a.Item][t].Rows.Keys)
                                if (orig[t].Rows.ContainsKey(id) && claimed[t].TryGetValue(id, out var o)) { other = o; break; }
                            if (other != null) break;
                        }

                        if (other != null)
                        {
                            a.Include = false;
                            a.Status = PieceStatus.Excluded;
                            a.Problems.Insert(0, a.Item.IsIncluded
                                ? $"Ті самі рядки є у новішому файлі {other.FileName} — цей файл пропущено"
                                : $"Дублює файл {other.FileName}");
                            continue;
                        }
                        if (!a.Include)
                        {
                            a.Status = PieceStatus.Excluded;
                            a.Notes.Insert(0, "Вимкнено — файл не буде склеєно");
                            continue;
                        }
                        foreach (var t in Dao.DataTables)
                            foreach (var id in snaps[a.Item][t].Rows.Keys)
                                if (orig[t].Rows.ContainsKey(id)) claimed[t][id] = a.Item;
                    }

                    // 3. Покриття: які ССП отримано, а які — ні
                    var total = new Dictionary<string, int>();
                    var covered = new Dictionary<string, int>();
                    var files = new Dictionary<string, SortedSet<string>>();
                    var bySsp = new Dictionary<string, Dictionary<string, int>>();
                    var idsBySsp = new Dictionary<string, List<int>>();
                    foreach (var t in Dao.DataTables)
                    {
                        var o = orig[t];
                        if (!o.Exists) continue;
                        foreach (var (id, _) in o.Rows)
                        {
                            string ssp = NormSsp(o.Get(id, Dao.SspField));
                            if (ssp.Length == 0) ssp = "(без ССП)";
                            total[ssp] = total.GetValueOrDefault(ssp) + 1;
                            if (!bySsp.TryGetValue(ssp, out var spMap)) bySsp[ssp] = spMap = new Dictionary<string, int>();
                            string sp = o.Get(id, Dao.SpField);
                            spMap[sp] = spMap.GetValueOrDefault(sp) + 1;
                            if (!idsBySsp.TryGetValue(ssp, out var ids)) idsBySsp[ssp] = ids = new List<int>();
                            ids.Add(id);
                            if (claimed[t].TryGetValue(id, out var by))
                            {
                                covered[ssp] = covered.GetValueOrDefault(ssp) + 1;
                                if (!files.TryGetValue(ssp, out var set)) files[ssp] = set = new SortedSet<string>();
                                set.Add(by.FileName);
                            }
                        }
                    }
                    static string Prefix(string ssp) => System.Text.RegularExpressions.Regex.Match(ssp, @"^\d+").Value;
                    var misassigned = Dao.FindMisassignedSsp(bySsp);
                    foreach (var (ssp, n) in total.OrderBy(x => x.Key, StringComparer.CurrentCulture))
                    {
                        int cov = covered.GetValueOrDefault(ssp);
                        bool unassigned = ssp == "(без ССП)";
                        bool dataError = false;
                        string note = "";
                        if (!unassigned && cov == 0 && misassigned.TryGetValue(ssp, out var sps))
                        {
                            // Помилка введення у вихідній базі: такого управління немає, файлу для нього не було
                            dataError = true;
                            string ids = string.Join(", ", idsBySsp[ssp].OrderBy(i => i));
                            note = $"Це не помилка розбивки чи склейки, а описка у вихідній базі: у рядку з ідентифікатором {ids} " +
                                   $"вказано ССП «{ssp}», а підрозділ (СП) — {sps}, тобто інше управління. Тому окремого файлу " +
                                   "для нього немає, і рядок залишиться таким, як у вихідній базі. Щоб повідомлення зникло, " +
                                   "виправте «Назва ССП» цього рядка у вихідній базі.";
                        }
                        else if (!unassigned && cov == 0)
                        {
                            // Типовий випадок: два ССП з однаковим номером. Стара версія програми записувала їх
                            // в один файл pl_srv_NN.accdb, тому одне з управлінь свого файлу не отримувало.
                            string prefix = Prefix(ssp);
                            string? twin = prefix.Length == 0 ? null
                                : total.Keys.FirstOrDefault(k => k != ssp && Prefix(k) == prefix && covered.ContainsKey(k));
                            if (twin != null)
                                note = $"Номер {prefix} збігається з «{twin}», тому окремого файлу, ймовірно, не створювали. Рядки залишаться як у вихідній базі.";
                        }
                        result.Coverage.Add(new CoverageItem
                        {
                            Ssp = ssp,
                            TotalRows = n,
                            CoveredRows = cov,
                            IsUnassigned = unassigned,
                            IsDataError = dataError,
                            Note = note,
                            Files = files.TryGetValue(ssp, out var f) ? string.Join(", ", f) : ""
                        });
                    }
                }

                foreach (var a in result.Pieces)
                    if (a.Status == PieceStatus.Error) a.Include = false;

                if (orig != null)
                {
                    // Один «чужий» файл — проблема файлу. Якщо ж не збігається більшість — найімовірніше,
                    // обрано не ту вихідну базу (наприклад, минулого місяця).
                    var valid = result.Pieces.Where(a => a.Status != PieceStatus.Error && a.CheckedRows > 0).ToList();
                    int foreignFiles = valid.Count(a => a.MostlyForeign);
                    int foreignRows = valid.Sum(a => a.ForeignRows), checkedRows = valid.Sum(a => a.CheckedRows);
                    if (valid.Count > 0 && (foreignFiles * 2 > valid.Count || (foreignRows >= 20 && foreignRows * 5 > checkedRows)))
                        result.OriginalMismatch =
                            $"Файли управлінь не збігаються з обраною вихідною базою: {foreignRows} з {checkedRows} рядків " +
                            (foreignFiles > 0 ? $"(у {foreignFiles} з {valid.Count} файлів) " : "") +
                            "відсутні в ній або належать іншим підрозділам. Ймовірно, обрано не ту базу — " +
                            "потрібна саме та, з якої робили розбивку для цих файлів.";
                }

                if (originalPath == null)
                    result.OriginalCandidate = result.Pieces.Where(a => a.LooksLikeFullBase)
                        .OrderByDescending(a => a.TotalRows).ThenBy(a => a.Item.FileTime)
                        .Select(a => a.Item).FirstOrDefault();

                progress?.Report((100, "Аналіз завершено"));
                return result;
            }
            finally { Dao.ReleaseAll(engine); }
        }

        private static void Fail(PieceAnalysis a, string message)
        {
            a.Status = PieceStatus.Error;
            a.Include = false;
            a.Problems.Insert(0, message);
            if (a.Units.Length == 0) a.Units = "—";
        }

        private static void Warn(PieceAnalysis a, string message)
        {
            if (a.Status == PieceStatus.Ok) a.Status = PieceStatus.Warning;
            a.Problems.Add(message);
        }

        private static void AnalyzePiece(PieceAnalysis a, Dictionary<string, TableSnapshot> ps, Dictionary<string, TableSnapshot>? orig, bool onlyEditable)
        {
            var units = new SortedSet<string>(StringComparer.CurrentCulture);
            var rowsParts = new List<string>();
            var changedParts = new List<string>();
            int totalRows = 0;

            if (ps.Values.All(s => !s.Exists))
            {
                Fail(a, "У файлі немає таблиць ТП ДСС — це не файл від управління");
                return;
            }

            foreach (var t in Dao.DataTables)
            {
                var p = ps[t];
                if (!p.Exists)
                {
                    Warn(a, $"Немає таблиці [{t}]");
                    rowsParts.Add("—"); changedParts.Add("—");
                    continue;
                }
                if (p.DuplicateIds.Count > 0)
                    Fail(a, $"[{t}]: повторюються ідентифікатори ({p.DuplicateIds.Count} шт.)");

                foreach (var id in p.Rows.Keys)
                {
                    string ssp = NormSsp(p.Get(id, Dao.SspField));
                    if (ssp.Length > 0) units.Add(ssp);
                }
                totalRows += p.Rows.Count;
                rowsParts.Add(p.Rows.Count.ToString());

                if (orig == null) { changedParts.Add("?"); continue; }
                var o = orig[t];
                if (!o.Exists) { changedParts.Add("—"); continue; }

                // Колонки, яких немає у файлі управління
                var missing = o.ScalarFields.Concat(o.ComplexFields)
                    .Where(f => p.IndexOf(f) < 0 && !p.ComplexFields.Contains(f, StringComparer.OrdinalIgnoreCase)).ToList();
                if (missing.Count > 0)
                    Warn(a, $"[{t}]: видалено колонки {string.Join(", ", missing)} — їх значення залишаться з вихідної бази");

                var common = o.ScalarFields.Where(f => !f.Equals(Dao.PkField, StringComparison.OrdinalIgnoreCase) && p.IndexOf(f) >= 0)
                    .Select(f => (Name: f, o: o.IndexOf(f), p: p.IndexOf(f))).ToList();
                var commonComplex = o.ComplexFields.Where(f => p.ComplexFields.Contains(f, StringComparer.OrdinalIgnoreCase)).ToList();
                int sspIdx = o.IndexOf(Dao.SspField);

                int changed = 0, added = 0, foreign = 0, foreignEdits = 0;
                var foreignFields = new SortedSet<string>(StringComparer.CurrentCulture);
                int spIdx = o.IndexOf(Dao.SpField);
                foreach (var (id, prow) in p.Rows)
                {
                    if (!o.Rows.TryGetValue(id, out var orow)) { added++; foreign++; continue; }
                    bool diff = false, foreignEdit = false;
                    foreach (var c in common)
                    {
                        if (orow[c.o] == prow[c.p]) continue;
                        if (c.o == sspIdx && NormSsp(orow[c.o]) == NormSsp(prow[c.p])) continue;
                        diff = true;
                        if (Dao.IsForeignField(c.Name)) { foreignEdit = true; foreignFields.Add(c.Name); }
                    }
                    foreach (var f in commonComplex)
                    {
                        if (o.GetComplex(f, id) == p.GetComplex(f, id)) continue;
                        diff = true;
                        if (Dao.IsForeignField(f)) { foreignEdit = true; foreignFields.Add(f); }
                    }
                    if (diff) changed++;
                    if (foreignEdit) foreignEdits++;
                    bool sspDiff = sspIdx >= 0 && NormSsp(orow[sspIdx]) != NormSsp(p.Get(id, Dao.SspField));
                    // Управління не змінюють назви ССП/СП, тож розбіжність тут означає, що рядок з іншої версії бази
                    if (sspDiff || (spIdx >= 0 && p.IndexOf(Dao.SpField) >= 0 && orow[spIdx] != p.Get(id, Dao.SpField))) foreign++;
                }
                a.ForeignRows += foreign;
                a.CheckedRows += p.Rows.Count;
                a.ChangedTotal += changed;
                changedParts.Add(changed.ToString());

                if (added > 0) Warn(a, $"[{t}]: {added} нових рядків — будуть додані в кінець таблиці");
                if (foreignEdits > 0)
                    Warn(a, $"[{t}]: у {foreignEdits} рядках змінено поля, які управління не заповнює ({string.Join(", ", foreignFields)}) — " +
                            (onlyEditable ? "ці зміни не переносяться, значення залишаться з вихідної бази"
                                          : "увага: захист вимкнено, ці зміни буде перенесено"));

                // Рядки, які управління видалило (є у вихідній базі для тих самих ССП/СП, але немає у файлі)
                var pairs = new HashSet<string>(p.Rows.Keys.Select(id => NormSsp(p.Get(id, Dao.SspField)) + "|" + p.Get(id, Dao.SpField)));
                int deleted = o.Rows.Keys.Count(id => !p.Rows.ContainsKey(id) && pairs.Contains(NormSsp(o.Get(id, Dao.SspField)) + "|" + o.Get(id, Dao.SpField)));
                if (deleted > 0) Warn(a, $"[{t}]: {deleted} рядків видалено управлінням — вони залишаться як у вихідній базі");
            }

            a.Units = units.Count switch
            {
                0 => "(порожній)",
                <= 2 => string.Join("; ", units),
                _ => $"{units.Count} підрозділів"
            };
            a.RowsText = string.Join(" + ", rowsParts);
            a.ChangedText = string.Join(" + ", changedParts);

            if (a.Status == PieceStatus.Error) return;
            if (totalRows == 0) { Fail(a, "Файл не містить жодного рядка"); return; }
            a.UnitCount = units.Count;
            a.TotalRows = totalRows;
            if (a.LooksLikeFullBase)
            {
                // Повна база захопила б усі рядки й витіснила справжні файли управлінь — не склеюємо її
                Fail(a, orig != null && a.ChangedTotal == 0
                    ? $"Це копія вихідної бази ({units.Count} підрозділів, змін немає), а не файл управління"
                    : $"Файл містить {units.Count} підрозділів — це повна база (вихідна чи склеєна), а не файл управління");
                return;
            }
            if (a.MostlyForeign)
            {
                if (a.Status == PieceStatus.Ok) a.Status = PieceStatus.Warning;
                a.Problems.Insert(0, $"{a.ForeignRows} з {a.CheckedRows} рядків не збігаються з вихідною базою — " +
                                     "схоже, файл зроблено з іншої бази (іншого місяця?)");
            }
            if (orig != null && a.ChangedTotal == 0) Warn(a, "Змін не виявлено — можливо, управління надіслало незаповнений файл");
            if (orig != null && a.ChangedTotal > 0) a.Notes.Add($"Змінено рядків: {a.ChangedTotal} — кнопка «Зміни»");
        }

        // ------------------------------------------------------------------ ПЕРЕГЛЯД ЗМІН

        /// <summary>
        /// Детальний перелік змін «було → стало» для вказаних файлів.
        /// Використовує ті самі знімки, що й аналіз, тому після аналізу працює майже миттєво.
        /// </summary>
        public async Task<ReviewResult> ReviewAsync(string? originalPath, IReadOnlyList<PieceItem> pieces, CancellationToken ct)
        {
            await _lock.WaitAsync(ct);
            try
            {
                return await Task.Run(() => Review(originalPath, pieces, ct), ct);
            }
            finally { _lock.Release(); }
        }

        private ReviewResult Review(string? originalPath, IReadOnlyList<PieceItem> pieces, CancellationToken ct)
        {
            var result = new ReviewResult();
            DBEngine engine = Dao.CreateEngine();
            try
            {
                var orig = originalPath != null ? GetSnapshots(engine, originalPath, ct) : null;
                var summary = new Dictionary<string, SspSummary>();
                var files = new Dictionary<string, SortedSet<string>>();
                SspSummary Sum(string ssp)
                {
                    if (!summary.TryGetValue(ssp, out var s)) summary[ssp] = s = new SspSummary { Ssp = ssp };
                    return s;
                }

                foreach (var piece in pieces)
                {
                    ct.ThrowIfCancellationRequested();
                    var ps = GetSnapshots(engine, piece.FilePath, ct);
                    foreach (var t in Dao.DataTables)
                    {
                        var p = ps[t];
                        if (!p.Exists) continue;
                        var changedIds = new HashSet<int>();
                        if (orig != null && orig[t].Exists)
                            foreach (var c in DiffTable(piece.FileName, t, orig[t], p, OnlyEditableFields))
                            {
                                result.Changes.Add(c);
                                if (c.Kind != KindDeleted) changedIds.Add(c.Id);
                            }

                        foreach (var id in p.Rows.Keys)
                        {
                            string ssp = SspOf(p, id);
                            var s = Sum(ssp);
                            s.Sent = true;
                            if (!files.TryGetValue(ssp, out var set)) files[ssp] = set = new SortedSet<string>(NaturalComparer.Instance);
                            set.Add(piece.FileName);
                            if (changedIds.Contains(id)) s.ChangedRows++;
                        }
                    }
                }

                // ССП з вихідної бази, від яких файлу немає
                if (orig != null)
                    foreach (var t in Dao.DataTables)
                    {
                        if (!orig[t].Exists) continue;
                        foreach (var id in orig[t].Rows.Keys) Sum(SspOf(orig[t], id));
                    }

                foreach (var (ssp, s) in summary)
                    if (files.TryGetValue(ssp, out var f)) s.Files = string.Join(", ", f);
                result.Summary.AddRange(summary.Values.OrderBy(s => s.Ssp, NaturalComparer.Instance));
                result.Changes.Sort((a, b) => CompareRows(a.Ssp, a.Sp, a.Table, a.Id, b.Ssp, b.Sp, b.Table, b.Id));
                return result;
            }
            finally { Dao.ReleaseAll(engine); }
        }

        // ------------------------------------------------------------------ ПЕРЕВІРКА ОДНОГО ФАЙЛУ

        /// <summary>
        /// Перевірка одного файлу управління без склейки: висновок аналізу, перелік змін та підсумки
        /// за полями й підрозділами (СП). Нічого не змінює.
        /// </summary>
        public async Task<FileCheckResult> CheckFileAsync(string? originalPath, PieceItem piece,
            IProgress<(double Percent, string Text)>? progress, CancellationToken ct)
        {
            await _lock.WaitAsync(ct);
            try
            {
                return await Task.Run(() =>
                {
                    var analysis = Analyze(originalPath, new[] { piece }, progress, ct);
                    var a = analysis.Pieces[0];
                    var result = new FileCheckResult
                    {
                        Analysis = a,
                        HasOriginal = originalPath != null,
                        IsOriginalCandidate = analysis.OriginalCandidate == piece
                    };
                    if (a.Status == PieceStatus.Error && a.TotalRows == 0) return result;

                    progress?.Report((100, "Підготовка переліку змін..."));
                    result.Review = Review(originalPath, new[] { piece }, ct);
                    FillCheckStats(result, piece, ct);
                    return result;
                }, ct);
            }
            finally { _lock.Release(); }
        }

        private void FillCheckStats(FileCheckResult r, PieceItem piece, CancellationToken ct)
        {
            // Знімки вже в кеші після аналізу
            DBEngine engine = Dao.CreateEngine();
            Dictionary<string, TableSnapshot> ps;
            try { ps = GetSnapshots(engine, piece.FilePath, ct); }
            finally { Dao.ReleaseAll(engine); }

            // Рядок вважаємо зміненим, якщо змінено щось, крім службових позначок форми
            var real = r.Review.Changes.Where(c => !Dao.ServiceFields.Contains(c.Field)).ToList();
            var changed = real.Where(c => c.Kind != KindDeleted).Select(c => (c.Table, c.Id)).ToHashSet();
            r.ChangedRows = real.Where(c => c.Kind == KindChanged).Select(c => (c.Table, c.Id)).Distinct().Count();
            r.AddedRows = real.Count(c => c.Kind == KindAdded);
            r.DeletedRows = real.Count(c => c.Kind == KindDeleted);
            r.ForeignEdits = real.Where(c => c.IsForeign).Select(c => (c.Table, c.Id)).Distinct().Count();

            foreach (var g in real.Where(c => c.Kind == KindChanged).GroupBy(c => c.Field)
                         .Select(g => new CheckStat(g.Key, g.Select(c => (c.Table, c.Id)).Distinct().Count(), 0, Dao.IsForeignField(g.Key)))
                         .OrderByDescending(s => Dao.EditableFields.Contains(s.Name)).ThenByDescending(s => s.Count))
                r.ByField.Add(g);

            var bySp = new Dictionary<string, (int Total, int Changed)>();
            foreach (var t in Dao.DataTables)
            {
                var p = ps[t];
                if (!p.Exists) continue;
                r.TotalRows += p.Rows.Count;
                foreach (var id in p.Rows.Keys)
                {
                    string sp = p.Get(id, Dao.SpField);
                    if (sp.Length == 0) sp = "(без СП)";
                    var (total, ch) = bySp.GetValueOrDefault(sp);
                    bySp[sp] = (total + 1, ch + (changed.Contains((t, id)) ? 1 : 0));
                }
            }
            r.BySp.AddRange(bySp.OrderBy(x => x.Key, NaturalComparer.Instance)
                .Select(x => new CheckStat(x.Key, x.Value.Changed, x.Value.Total, false)));
        }

        public const string KindChanged = "Змінено";
        public const string KindAdded = "Новий рядок";
        public const string KindDeleted = "Видалено";

        private static int CompareRows(string sspA, string spA, string tA, int idA, string sspB, string spB, string tB, int idB)
        {
            int c = NaturalComparer.Instance.Compare(sspA, sspB);
            if (c == 0) c = string.Compare(spA, spB, StringComparison.CurrentCulture);
            if (c == 0) c = Array.IndexOf(Dao.DataTables, tA).CompareTo(Array.IndexOf(Dao.DataTables, tB));
            if (c == 0) c = idA.CompareTo(idB);
            return c;
        }

        private static string SspOf(TableSnapshot t, int id)
        {
            string ssp = NormSsp(t.Get(id, Dao.SspField));
            return ssp.Length == 0 ? "(без ССП)" : ssp;
        }

        /// <summary>Коротка назва рядка для людини: найменування ПС або назва ДСС.</summary>
        private static string RowName(TableSnapshot t, int id)
        {
            foreach (var f in new[] { "Найменування ПС", "Назва ДСС", "Результат", "Код ПС" })
            {
                string v = t.Get(id, f);
                if (v.Length > 0) return v;
            }
            return "";
        }

        private static IEnumerable<ChangeRecord> DiffTable(string file, string table, TableSnapshot o, TableSnapshot p, bool onlyEditable)
        {
            var common = o.ScalarFields.Where(f => !f.Equals(Dao.PkField, StringComparison.OrdinalIgnoreCase) && p.IndexOf(f) >= 0)
                .Select(f => (Name: f, O: o.IndexOf(f), P: p.IndexOf(f))).ToList();
            var commonComplex = o.ComplexFields.Where(f => p.ComplexFields.Contains(f, StringComparer.OrdinalIgnoreCase)).ToList();

            ChangeRecord Make(TableSnapshot src, int id, string kind, string field, string oldV, string newV) => new()
            {
                File = file, Table = table, Id = id, Kind = kind, Field = field, Old = oldV, New = newV,
                Ssp = SspOf(src, id), Sp = src.Get(id, Dao.SpField), Name = RowName(src, id),
                IsForeign = kind == KindChanged && Dao.IsForeignField(field),
                IsApplied = kind != KindChanged || Dao.IsCopied(field, onlyEditable)
            };

            foreach (var (id, prow) in p.Rows)
            {
                if (!o.Rows.TryGetValue(id, out var orow))
                {
                    yield return Make(p, id, KindAdded, "", "", "");
                    continue;
                }
                foreach (var c in common)
                {
                    string ov = orow[c.O], pv = prow[c.P];
                    if (ov == pv) continue;
                    if (c.Name.Equals(Dao.SspField, StringComparison.OrdinalIgnoreCase) && NormSsp(ov) == NormSsp(pv)) continue;
                    yield return Make(p, id, KindChanged, c.Name, ov, pv);
                }
                foreach (var cf in commonComplex)
                {
                    string ov = o.GetComplex(cf, id), pv = p.GetComplex(cf, id);
                    if (ov != pv) yield return Make(p, id, KindChanged, cf, ov, pv);
                }
            }

            // Рядки, які управління видалило (є у вихідній базі для тих самих ССП/СП, але немає у файлі)
            var pairs = new HashSet<string>(p.Rows.Keys.Select(id => NormSsp(p.Get(id, Dao.SspField)) + "|" + p.Get(id, Dao.SpField)));
            foreach (var id in o.Rows.Keys)
                if (!p.Rows.ContainsKey(id) && pairs.Contains(NormSsp(o.Get(id, Dao.SspField)) + "|" + o.Get(id, Dao.SpField)))
                    yield return Make(o, id, KindDeleted, "", "", "");
        }

        // ------------------------------------------------------------------ СКЛЕЙКА

        public async Task<MergeOutcome> MergeAsync(string originalPath, IReadOnlyList<PieceItem> pieces, string resultPath,
            IProgress<(double Percent, string Text)> progress, CancellationToken ct)
        {
            await _lock.WaitAsync(ct);
            try
            {
                return await Task.Run(() => Merge(originalPath, pieces, resultPath, progress, ct), ct);
            }
            finally { _lock.Release(); }
        }

        private MergeOutcome Merge(string originalPath, IReadOnlyList<PieceItem> pieces, string resultPath,
            IProgress<(double Percent, string Text)> progress, CancellationToken ct)
        {
            var sw = Stopwatch.StartNew();
            bool onlyEditable = OnlyEditableFields;
            var outcome = new MergeOutcome { ResultPath = resultPath, OnlyEditableFields = onlyEditable };
            string resultDir = Path.GetDirectoryName(resultPath) ?? ".";
            bool success = false;

            if (Path.GetFullPath(resultPath).Equals(Path.GetFullPath(originalPath), StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("Не можна зберігати результат поверх вихідної бази. Оберіть інше ім'я файлу.");

            // Склеюємо в тимчасовий файл поруч і лише після успішної перевірки замінюємо ним результат.
            // Так попередня склеєна база (при повторній склейці) не губиться, якщо щось піде не так.
            string workPath = Path.Combine(resultDir, "~" + Path.GetFileNameWithoutExtension(resultPath) + ".склейка.accdb");
            if (File.Exists(resultPath) && IsLocked(resultPath))
                throw new InvalidOperationException($"Файл {Path.GetFileName(resultPath)} відкритий в іншій програмі (Access?). Закрийте його та повторіть склейку.");

            // Файли управлінь можуть називатися як завгодно і лежати будь-де (мережа, OneDrive, довгі шляхи,
            // символи «;» чи «'» у назві). Щоб це не заважало приєднанню таблиць, склеюємо з їхніх копій
            // з простими іменами у тимчасовій папці.
            string linkDir = Path.Combine(InputFiles.TempRoot, "merge_" + Guid.NewGuid().ToString("N")[..8]);
            DBEngine? engine = Dao.CreateEngine();
            try
            {
                progress.Report((0, "Читання файлів..."));
                var orig = GetSnapshots(engine, originalPath, ct);
                var pieceSnaps = pieces.ToDictionary(p => p, p => GetSnapshots(engine, p.FilePath, ct));

                Directory.CreateDirectory(linkDir);
                var linkPaths = new Dictionary<PieceItem, string>();
                for (int i = 0; i < pieces.Count; i++)
                {
                    string copy = Path.Combine(linkDir, $"piece_{i + 1}.accdb");
                    File.Copy(pieces[i].FilePath, copy, true);
                    File.SetAttributes(copy, FileAttributes.Normal);
                    linkPaths[pieces[i]] = copy;
                }

                progress.Report((2, "Копіювання вихідної бази..."));
                File.Copy(originalPath, workPath, true);
                File.SetAttributes(workPath, FileAttributes.Normal);

                Database db = Dao.OpenExclusive(engine, workPath);
                try
                {
                    foreach (var t in Dao.DataTables)
                        if (orig[t].Exists)
                            db.Execute($"UPDATE [{t}] SET [{Dao.SspField}] = {Dao.Q(Dao.ActualSspName)} WHERE [{Dao.SspField}] = {Dao.Q(Dao.LegacySspName)}", Dao.FailOnError);

                    int steps = pieces.Count * Dao.DataTables.Length, step = 0;
                    foreach (var piece in pieces)
                    {
                        foreach (var t in Dao.DataTables)
                        {
                            ct.ThrowIfCancellationRequested();
                            progress.Report((5 + 80.0 * step++ / steps, $"Склейка {piece.FileName}: [{t}]"));
                            if (!orig[t].Exists || !pieceSnaps[piece][t].Exists || pieceSnaps[piece][t].Rows.Count == 0) continue;
                            try
                            {
                                ApplyPiece(db, t, linkPaths[piece], orig[t], pieceSnaps[piece][t], onlyEditable, outcome, ct);
                            }
                            catch (OperationCanceledException) { throw; }
                            catch (Exception ex)
                            {
                                throw new InvalidOperationException($"Помилка при обробці {piece.FileName}, таблиця [{t}]: {ex.Message}", ex);
                            }
                        }
                    }
                }
                finally { db.Close(); }

                // Перевірка результату
                progress.Report((88, "Перевірка результату..."));
                var expected = BuildExpected(orig, pieces.Select(p => pieceSnaps[p]).ToList(), onlyEditable);
                var mismatches = new List<string>();
                Database dbr = Dao.OpenReadOnly(engine, workPath);
                try
                {
                    foreach (var t in Dao.DataTables)
                    {
                        if (!orig[t].Exists) continue;
                        var res = TableSnapshot.Load(dbr, t, ct);
                        Verify(t, orig[t], expected[t], res, mismatches);
                    }
                }
                finally { dbr.Close(); }
                outcome.Mismatches = mismatches.Count;

                // Знімаємо блокування DAO з робочого файлу й ставимо його на місце результату
                ct.ThrowIfCancellationRequested();
                Dao.ReleaseAll(engine);
                engine = null;
                progress.Report((96, "Збереження результату..."));
                File.Move(workPath, resultPath, overwrite: true);

                outcome.Duration = sw.Elapsed;
                progress.Report((97, "Формування звіту..."));
                outcome.ReportPath = WriteReport(originalPath, resultPath, pieces, pieceSnaps, orig, outcome, mismatches);
                progress.Report((100, outcome.Verified ? "Склейку завершено, перевірка пройдена" : "Склейку завершено з розбіжностями"));
                success = true;
                return outcome;
            }
            finally
            {
                if (engine != null) Dao.ReleaseAll(engine);
                if (!success) { try { File.Delete(workPath); } catch { } }
                try { if (Directory.Exists(linkDir)) Directory.Delete(linkDir, true); } catch { }
            }
        }

        private static bool IsLocked(string path)
        {
            try
            {
                using var fs = new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
                return false;
            }
            catch (IOException) { return true; }
            catch (UnauthorizedAccessException) { return false; }
        }

        private static void ApplyPiece(Database db, string table, string piecePath, TableSnapshot o, TableSnapshot p, bool onlyEditable,
            MergeOutcome outcome, CancellationToken ct)
        {
            string link = "tmp_link_" + Guid.NewGuid().ToString("N")[..8];
            TableDef td = db.CreateTableDef(link);
            td.Connect = ";DATABASE=" + piecePath;
            td.SourceTableName = table;
            db.TableDefs.Append(td);
            try
            {
                // 1. Звичайні поля: один запит UPDATE ... INNER JOIN по ідентифікатору
                var common = CopiedScalar(o, p, onlyEditable);
                if (common.Count > 0)
                {
                    string set = string.Join(", ", common.Select(f => $"d.[{f}] = s.[{f}]"));
                    db.Execute($"UPDATE [{table}] AS d INNER JOIN [{link}] AS s ON d.[{Dao.PkField}] = s.[{Dao.PkField}] SET {set}", Dao.FailOnError);
                    outcome.UpdatedRows += db.RecordsAffected;
                }

                // Зміни в полях, які управління не заповнює, — не переносяться (лише рахуємо для звіту)
                if (onlyEditable)
                {
                    var skipped = o.ScalarFields.Where(f => p.IndexOf(f) >= 0 && !Dao.IsCopied(f, true) && Dao.IsForeignField(f))
                        .Select(f => (o: o.IndexOf(f), p: p.IndexOf(f), ssp: f.Equals(Dao.SspField, StringComparison.OrdinalIgnoreCase))).ToList();
                    foreach (var (id, prow) in p.Rows)
                        if (o.Rows.TryGetValue(id, out var orow))
                            outcome.SkippedForeignEdits += skipped.Count(s => s.ssp ? NormSsp(orow[s.o]) != NormSsp(prow[s.p]) : orow[s.o] != prow[s.p]);
                }

                // Пробіли на початку й у кінці значень, які вводили управління
                var trim = Dao.TrimmedFields.Where(f => common.Contains(f, StringComparer.OrdinalIgnoreCase)).ToList();
                var updatedIds = p.Rows.Keys.Where(o.Rows.ContainsKey).ToList();
                if (trim.Count > 0)
                    foreach (var chunk in updatedIds.Chunk(200))
                    {
                        ct.ThrowIfCancellationRequested();
                        string cols = string.Join(", ", trim.Select(f => $"[{f}]"));
                        Recordset rs = db.OpenRecordset($"SELECT [{Dao.PkField}], {cols} FROM [{table}] WHERE [{Dao.PkField}] IN ({string.Join(",", chunk)})", Dao.OpenDynaset);
                        try
                        {
                            while (!rs.EOF)
                            {
                                bool editing = false;
                                foreach (var f in trim)
                                {
                                    if (rs.Fields[f].Value is not string s || s.Trim() == s) continue;
                                    object t = TrimValue(s);
                                    if (!editing) { rs.Edit(); editing = true; }
                                    rs.Fields[f].Value = t;
                                    outcome.TrimmedValues++;
                                }
                                if (editing) rs.Update();
                                rs.MoveNext();
                            }
                        }
                        finally { rs.Close(); }
                    }

                var commonComplex = CopiedComplex(o, p, onlyEditable);

                // 2. Багатозначні поля: редагуємо лише рядки, де значення відрізняються
                foreach (var cf in commonComplex)
                {
                    var diff = p.Rows.Keys.Where(id => o.Rows.ContainsKey(id) && o.GetComplex(cf, id) != p.GetComplex(cf, id)).ToList();
                    foreach (var chunk in diff.Chunk(200))
                    {
                        ct.ThrowIfCancellationRequested();
                        string ids = string.Join(",", chunk);
                        Recordset rsS = db.OpenRecordset($"SELECT [{Dao.PkField}], [{cf}] FROM [{link}] WHERE [{Dao.PkField}] IN ({ids}) ORDER BY [{Dao.PkField}]", Dao.OpenSnapshot);
                        Recordset rsD = db.OpenRecordset($"SELECT [{Dao.PkField}], [{cf}] FROM [{table}] WHERE [{Dao.PkField}] IN ({ids}) ORDER BY [{Dao.PkField}]", Dao.OpenDynaset);
                        try
                        {
                            while (!rsS.EOF && !rsD.EOF)
                            {
                                int a = Convert.ToInt32(rsS.Fields[0].Value), b = Convert.ToInt32(rsD.Fields[0].Value);
                                if (a < b) { rsS.MoveNext(); continue; }
                                if (b < a) { rsD.MoveNext(); continue; }
                                rsD.Edit();
                                CopyComplex(rsS.Fields[1], rsD.Fields[1]);
                                rsD.Update();
                                outcome.ComplexEdits++;
                                rsS.MoveNext(); rsD.MoveNext();
                            }
                        }
                        finally { rsS.Close(); rsD.Close(); }
                    }
                }

                // 3. Нові рядки, яких немає у вихідній базі
                var newIds = p.Rows.Keys.Where(id => !o.Rows.ContainsKey(id)).OrderBy(id => id).ToList();
                if (newIds.Count > 0)
                {
                    bool autoInc = Dao.IsAutoIncrement(db, table, Dao.PkField);
                    var allComplex = CopiedComplex(o, p, onlyEditable: false);
                    var insertFields = o.ScalarFields.Where(f => p.IndexOf(f) >= 0 &&
                        !(autoInc && f.Equals(Dao.PkField, StringComparison.OrdinalIgnoreCase))).ToList();
                    Recordset rsD = db.OpenRecordset($"SELECT * FROM [{table}] WHERE 1=0", Dao.OpenDynaset);
                    try
                    {
                        foreach (var chunk in newIds.Chunk(200))
                        {
                            Recordset rsS = db.OpenRecordset($"SELECT * FROM [{link}] WHERE [{Dao.PkField}] IN ({string.Join(",", chunk)}) ORDER BY [{Dao.PkField}]", Dao.OpenSnapshot);
                            try
                            {
                                while (!rsS.EOF)
                                {
                                    rsD.AddNew();
                                    foreach (var f in insertFields)
                                    {
                                        object v = rsS.Fields[f].Value;
                                        if (v is string s && Dao.TrimmedFields.Contains(f, StringComparer.OrdinalIgnoreCase)) v = TrimValue(s);
                                        rsD.Fields[f].Value = v;
                                    }
                                    rsD.Update();
                                    // Новий рядок додається повністю, тож і всі його багатозначні поля
                                    if (allComplex.Count > 0)
                                    {
                                        Array bm = rsD.LastModified;
                                        rsD.set_Bookmark(ref bm);
                                        rsD.Edit();
                                        foreach (var cf in allComplex) CopyComplex(rsS.Fields[cf], rsD.Fields[cf]);
                                        rsD.Update();
                                    }
                                    outcome.NewRows++;
                                    rsS.MoveNext();
                                }
                            }
                            finally { rsS.Close(); }
                        }
                    }
                    finally { rsD.Close(); }
                }
            }
            finally
            {
                db.TableDefs.Delete(link);
            }
        }

        /// <summary>Значення без пробілів на початку й у кінці; порожній рядок стає NULL (поля можуть не дозволяти "").</summary>
        private static object TrimValue(string s)
        {
            string t = s.Trim();
            return t.Length == 0 ? DBNull.Value : t;
        }

        private static void CopyComplex(Field src, Field dst)
        {
            if (src.Value is not Recordset2 cs || dst.Value is not Recordset2 cd) return;
            if (!(cd.BOF && cd.EOF))
            {
                cd.MoveFirst();
                while (!cd.EOF) { cd.Delete(); cd.MoveNext(); }
            }
            if (!(cs.BOF && cs.EOF))
            {
                cs.MoveFirst();
                while (!cs.EOF)
                {
                    cd.AddNew();
                    for (int i = 0; i < cs.Fields.Count; i++)
                    {
                        Field f = cs.Fields[i];
                        try { cd.Fields[f.Name].Value = f.Value; } catch { /* службові поля вкладень */ }
                    }
                    cd.Update();
                    cs.MoveNext();
                }
            }
        }

        // ------------------------------------------------------------------ ПЕРЕВІРКА

        private class Expected
        {
            public Dictionary<int, string[]> Rows { get; } = new();
            public Dictionary<string, Dictionary<int, string>> Complex { get; } = new(StringComparer.OrdinalIgnoreCase);
            public int NewRows { get; set; }
        }

        private static Dictionary<string, Expected> BuildExpected(Dictionary<string, TableSnapshot> orig, List<Dictionary<string, TableSnapshot>> pieces,
            bool onlyEditable)
        {
            var result = new Dictionary<string, Expected>();
            foreach (var t in Dao.DataTables)
            {
                var o = orig[t];
                var e = new Expected();
                result[t] = e;
                if (!o.Exists) continue;
                int sspIdx = o.IndexOf(Dao.SspField);
                foreach (var (id, row) in o.Rows)
                {
                    var copy = (string[])row.Clone();
                    if (sspIdx >= 0) copy[sspIdx] = NormSsp(copy[sspIdx]);
                    e.Rows[id] = copy;
                }
                foreach (var cf in o.ComplexFields) e.Complex[cf] = new Dictionary<int, string>(o.Complex[cf]);

                foreach (var ps in pieces)
                {
                    var p = ps[t];
                    if (!p.Exists) continue;
                    var common = CopiedScalar(o, p, onlyEditable).Select(f => (o: o.IndexOf(f), p: p.IndexOf(f))).ToList();
                    var commonComplex = CopiedComplex(o, p, onlyEditable);
                    foreach (var (id, prow) in p.Rows)
                    {
                        if (!e.Rows.TryGetValue(id, out var erow)) { e.NewRows++; continue; }
                        foreach (var (oi, pi) in common) erow[oi] = prow[pi];
                        foreach (var cf in commonComplex) e.Complex[cf][id] = p.GetComplex(cf, id);
                    }
                }
            }
            return result;
        }

        private static void Verify(string t, TableSnapshot o, Expected e, TableSnapshot res, List<string> mismatches)
        {
            void Add(string s) { if (mismatches.Count < 100_000) mismatches.Add($"[{t}] {s}"); }

            var missingCols = o.ScalarFields.Where(f => res.IndexOf(f) < 0).ToList();
            foreach (var f in missingCols) Add($"відсутня колонка «{f}»");

            foreach (var (id, erow) in e.Rows)
            {
                if (!res.Rows.TryGetValue(id, out var rrow)) { Add($"ID {id}: рядок відсутній"); continue; }
                for (int i = 0; i < o.ScalarFields.Count; i++)
                {
                    int ri = res.IndexOf(o.ScalarFields[i]);
                    if (ri >= 0 && rrow[ri] != erow[i])
                        Add($"ID {id}: «{o.ScalarFields[i]}» = «{rrow[ri]}», очікувалось «{erow[i]}»");
                }
                foreach (var cf in o.ComplexFields)
                {
                    string ev = e.Complex[cf].GetValueOrDefault(id, "");
                    string rv = res.GetComplex(cf, id);
                    if (ev != rv) Add($"ID {id}: «{cf}» = «{rv}», очікувалось «{ev}»");
                }
            }

            int extra = res.Rows.Keys.Count(id => !e.Rows.ContainsKey(id));
            if (extra != e.NewRows) Add($"нових рядків {extra}, очікувалось {e.NewRows}");
            if (res.DuplicateIds.Count > 0) Add($"повторюються ідентифікатори: {res.DuplicateIds.Count} шт.");
        }

        // ------------------------------------------------------------------ ЗВІТ

        private static string WriteReport(string originalPath, string resultPath, IReadOnlyList<PieceItem> pieces,
            Dictionary<PieceItem, Dictionary<string, TableSnapshot>> pieceSnaps, Dictionary<string, TableSnapshot> orig,
            MergeOutcome outcome, List<string> mismatches)
        {
            var sb = new StringBuilder();
            sb.AppendLine("ЗВІТ ПРО СКЛЕЙКУ ТП ДСС");
            sb.AppendLine($"Дата:            {DateTime.Now:dd.MM.yyyy HH:mm}");
            sb.AppendLine($"Вихідна база:    {originalPath}");
            sb.AppendLine($"Результат:       {resultPath}");
            sb.AppendLine($"Тривалість:      {outcome.Duration:mm\\:ss}");
            sb.AppendLine();
            sb.AppendLine($"Файлів склеєно:  {pieces.Count}");
            sb.AppendLine($"Оновлено рядків: {outcome.UpdatedRows}");
            sb.AppendLine($"Оновлено «Місяць відображення» та ін. багатозначних полів: {outcome.ComplexEdits}");
            sb.AppendLine($"Додано нових рядків: {outcome.NewRows}");
            sb.AppendLine(outcome.OnlyEditableFields
                ? $"Захист від випадкових правок: увімкнено (переносяться лише поля {string.Join(", ", Dao.EditableFields)}); " +
                  $"не перенесено змін в інших полях: {outcome.SkippedForeignEdits}"
                : "Захист від випадкових правок: ВИМКНЕНО — перенесено зміни в усіх полях");
            if (outcome.TrimmedValues > 0)
                sb.AppendLine($"Прибрано зайві пробіли на початку/в кінці значень: {outcome.TrimmedValues}");
            sb.AppendLine();
            sb.AppendLine(outcome.Verified
                ? "ПЕРЕВІРКА: ✅ результат повністю відповідає вихідній базі з внесеними змінами управлінь."
                : $"ПЕРЕВІРКА: ❌ знайдено розбіжностей: {outcome.Mismatches}");
            sb.AppendLine();

            sb.AppendLine("ФАЙЛИ:");
            foreach (var p in pieces)
            {
                var s = pieceSnaps[p];
                string rows = string.Join(" + ", Dao.DataTables.Select(t => s[t].Exists ? s[t].Rows.Count.ToString() : "—"));
                sb.AppendLine($"  {p.FileName,-28} рядків: {rows,-14} {p.Units}");
            }
            sb.AppendLine();

            // Не надіслані ССП
            var covered = new HashSet<string>();
            foreach (var t in Dao.DataTables)
                foreach (var p in pieces)
                    if (pieceSnaps[p][t].Exists)
                        foreach (var id in pieceSnaps[p][t].Rows.Keys)
                            covered.Add(t + "|" + id);
            var notSent = new SortedDictionary<string, int>(StringComparer.CurrentCulture);
            foreach (var t in Dao.DataTables)
            {
                if (!orig[t].Exists) continue;
                foreach (var id in orig[t].Rows.Keys)
                    if (!covered.Contains(t + "|" + id))
                    {
                        string ssp = NormSsp(orig[t].Get(id, Dao.SspField));
                        notSent[ssp] = notSent.GetValueOrDefault(ssp) + 1;
                    }
            }
            if (notSent.Count > 0)
            {
                var bySsp = new Dictionary<string, Dictionary<string, int>>();
                foreach (var t in Dao.DataTables)
                {
                    if (!orig[t].Exists) continue;
                    foreach (var id in orig[t].Rows.Keys)
                    {
                        string ssp = NormSsp(orig[t].Get(id, Dao.SspField)), sp = orig[t].Get(id, Dao.SpField);
                        if (!bySsp.TryGetValue(ssp, out var m)) bySsp[ssp] = m = new Dictionary<string, int>();
                        m[sp] = m.GetValueOrDefault(sp) + 1;
                    }
                }
                var misassigned = Dao.FindMisassignedSsp(bySsp);

                sb.AppendLine("НЕ НАДІСЛАНО (рядки залишились як у вихідній базі):");
                foreach (var (ssp, n) in notSent)
                    sb.AppendLine($"  {n,6} рядк.  {ssp}" + (misassigned.TryGetValue(ssp, out var sps)
                        ? $"  ← описка у вихідній базі: СП {sps} належить іншому управлінню, файл не потрібен"
                        : ""));
                sb.AppendLine();
            }

            if (mismatches.Count > 0)
            {
                sb.AppendLine("РОЗБІЖНОСТІ (перші 500):");
                foreach (var m in mismatches.Take(500)) sb.AppendLine("  " + m);
            }

            string reportPath = Path.Combine(Path.GetDirectoryName(resultPath) ?? ".",
                Path.GetFileNameWithoutExtension(resultPath) + "_звіт.txt");
            File.WriteAllText(reportPath, sb.ToString(), new UTF8Encoding(true));
            return reportPath;
        }
    }
}
