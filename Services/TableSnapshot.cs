using Microsoft.Office.Interop.Access.Dao;

namespace TPDSSDataManager.Services
{
    /// <summary>
    /// Знімок однієї таблиці в пам'яті: значення всіх полів кожного рядка за ключем Ідентифікатор.
    /// Використовується для аналізу файлів та перевірки результату склейки.
    /// </summary>
    public class TableSnapshot
    {
        public string Table { get; init; } = "";
        public bool Exists { get; init; } = true;
        public List<string> ScalarFields { get; init; } = new();
        public List<string> ComplexFields { get; init; } = new();

        /// <summary>Значення звичайних полів (в порядку <see cref="ScalarFields"/>), нормалізовані до тексту.</summary>
        public Dictionary<int, string[]> Rows { get; } = new();

        /// <summary>Значення складних полів: поле → (Ідентифікатор → відсортовані значення).</summary>
        public Dictionary<string, Dictionary<int, string>> Complex { get; } = new(StringComparer.OrdinalIgnoreCase);

        public List<int> DuplicateIds { get; } = new();

        private Dictionary<string, int>? _index;

        public int IndexOf(string field)
        {
            _index ??= ScalarFields.Select((f, i) => (f, i)).ToDictionary(x => x.f, x => x.i, StringComparer.OrdinalIgnoreCase);
            return _index.TryGetValue(field, out int i) ? i : -1;
        }

        public string Get(int id, string field)
        {
            int i = IndexOf(field);
            return i >= 0 && Rows.TryGetValue(id, out var row) ? row[i] : "";
        }

        public string GetComplex(string field, int id) =>
            Complex.TryGetValue(field, out var map) && map.TryGetValue(id, out var v) ? v : "";

        public static TableSnapshot Missing(string table) => new() { Table = table, Exists = false };

        public static TableSnapshot Load(Database db, string table, CancellationToken ct = default)
        {
            if (!Dao.TableExists(db, table)) return Missing(table);

            var (scalar, complex) = Dao.GetFields(db, table);
            var snap = new TableSnapshot { Table = table, ScalarFields = scalar, ComplexFields = complex };

            int pk = snap.IndexOf(Dao.PkField);
            if (pk < 0) throw new InvalidOperationException($"У таблиці [{table}] немає поля [{Dao.PkField}].");

            string cols = string.Join(", ", scalar.Select(f => $"[{f}]"));
            foreach (var row in Dao.ReadRows(db, $"SELECT {cols} FROM [{table}]", ct))
            {
                if (row[pk] == null) continue;
                int id = Convert.ToInt32(row[pk]);
                var values = new string[scalar.Count];
                for (int i = 0; i < values.Length; i++) values[i] = Dao.Norm(row[i]);
                if (!snap.Rows.TryAdd(id, values)) snap.DuplicateIds.Add(id);
            }

            foreach (var cf in complex)
            {
                var lists = new Dictionary<int, List<string>>();
                Field f = db.TableDefs[table].Fields[cf];
                // 101 = вкладення: порівнюємо за іменами файлів; інші складні типи — багатозначні поля
                string part = (short)f.Type == 101 ? "FileName" : "Value";
                foreach (var row in Dao.ReadRows(db, $"SELECT [{Dao.PkField}], [{cf}].[{part}] FROM [{table}]", ct))
                {
                    if (row[0] == null) continue;
                    int id = Convert.ToInt32(row[0]);
                    if (!lists.TryGetValue(id, out var l)) lists[id] = l = new List<string>();
                    if (row[1] != null) l.Add(Dao.Norm(row[1]));
                }
                snap.Complex[cf] = lists.ToDictionary(k => k.Key, k => string.Join(", ", k.Value.OrderBy(x => x, StringComparer.Ordinal)));
            }
            return snap;
        }
    }
}
