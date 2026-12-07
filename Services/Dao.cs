using System.Runtime.InteropServices;
using Microsoft.Office.Interop.Access.Dao;

namespace TPDSSDataManager.Services
{
    /// <summary>
    /// Спільні константи та допоміжні методи для роботи з DAO.
    /// </summary>
    public static class Dao
    {
        /// <summary>Таблиці, які розбиваються, заповнюються управліннями та склеюються.</summary>
        public static readonly string[] DataTables = { "ТП ДСС(4рівень)", "ТП ДСС_123" };

        public const string PkField = "Ідентифікатор";
        public const string SspField = "Назва ССП";
        public const string SpField = "Назва СП";

        // Стара назва ССП, яку потрібно замінювати на актуальну
        public const string LegacySspName = "04. Управління координації";
        public const string ActualSspName = "04. Управління координації процесу збирання даних";

        public const int OpenDynaset = (int)RecordsetTypeEnum.dbOpenDynaset;
        public const int OpenSnapshot = (int)RecordsetTypeEnum.dbOpenSnapshot;
        public const int FailOnError = (int)RecordsetOptionEnum.dbFailOnError;

        public static DBEngine CreateEngine()
        {
            try
            {
                return new DBEngine();
            }
            catch (COMException ex)
            {
                throw new InvalidOperationException(
                    "Не знайдено Microsoft Access Database Engine (DAO). Встановіть MS Access або Access Database Engine x64.", ex);
            }
        }

        public static Database OpenReadOnly(DBEngine engine, string path) => engine.OpenDatabase(path, false, true);

        public static Database OpenExclusive(DBEngine engine, string path) => engine.OpenDatabase(path, true, false);

        public static string Q(string value) => "'" + value.Replace("'", "''") + "'";

        public static bool TableExists(Database db, string table)
        {
            db.TableDefs.Refresh();
            foreach (TableDef td in db.TableDefs)
                if (string.Equals(td.Name, table, StringComparison.OrdinalIgnoreCase)) return true;
            return false;
        }

        /// <summary>Повертає поля таблиці: звичайні та складні (багатозначні/вкладення, тип ≥ 101).</summary>
        public static (List<string> Scalar, List<string> Complex) GetFields(Database db, string table)
        {
            var scalar = new List<string>();
            var complex = new List<string>();
            Recordset rs = db.OpenRecordset($"SELECT * FROM [{table}] WHERE 1=0", OpenSnapshot);
            try
            {
                for (int i = 0; i < rs.Fields.Count; i++)
                {
                    Field f = rs.Fields[i];
                    if ((short)f.Type >= 101) complex.Add(f.Name); else scalar.Add(f.Name);
                }
            }
            finally { rs.Close(); }
            return (scalar, complex);
        }

        public static bool IsAutoIncrement(Database db, string table, string field)
        {
            Field f = db.TableDefs[table].Fields[field];
            return (f.Attributes & (int)FieldAttributeEnum.dbAutoIncrField) != 0;
        }

        /// <summary>Швидко читає всі рядки запиту пачками через GetRows.</summary>
        public static IEnumerable<object?[]> ReadRows(Database db, string sql, CancellationToken ct = default)
        {
            Recordset rs = db.OpenRecordset(sql, OpenSnapshot);
            try
            {
                int fieldCount = rs.Fields.Count;
                while (!rs.EOF)
                {
                    ct.ThrowIfCancellationRequested();
                    var block = (object[,])rs.GetRows(5000);
                    int rows = block.GetLength(1);
                    for (int r = 0; r < rows; r++)
                    {
                        var row = new object?[fieldCount];
                        for (int c = 0; c < fieldCount; c++)
                        {
                            object v = block[c, r];
                            row[c] = v is DBNull ? null : v;
                        }
                        yield return row;
                    }
                }
            }
            finally { rs.Close(); }
        }

        public static object? Scalar(Database db, string sql)
        {
            Recordset rs = db.OpenRecordset(sql, OpenSnapshot);
            try { return rs.EOF ? null : rs.Fields[0].Value is DBNull ? null : rs.Fields[0].Value; }
            finally { rs.Close(); }
        }

        /// <summary>Нормалізоване текстове значення для порівняння.</summary>
        public static string Norm(object? v) => v == null ? "" : (Convert.ToString(v) ?? "").Trim();

        public static void Release(object? com)
        {
            if (com == null) return;
            try { Marshal.FinalReleaseComObject(com); } catch { }
        }

        /// <summary>Звільняє COM-об'єкти DAO, щоб Access зняв блокування файлів (.laccdb).</summary>
        public static void ReleaseAll(DBEngine? engine)
        {
            Release(engine);
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();
        }

        /// <summary>Стискає базу (Compact) на місці.</summary>
        public static void Compact(DBEngine engine, string path)
        {
            string tmp = path + ".compact.tmp";
            if (File.Exists(tmp)) File.Delete(tmp);
            engine.CompactDatabase(path, tmp);
            File.Delete(path);
            File.Move(tmp, path);
        }
    }
}
