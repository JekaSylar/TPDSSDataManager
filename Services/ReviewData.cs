namespace TPDSSDataManager.Services
{
    /// <summary>Одна зміна у файлі управління порівняно з вихідною базою: «було → стало».</summary>
    public class ChangeRecord
    {
        public string File { get; init; } = "";
        public string Ssp { get; init; } = "";
        public string Sp { get; init; } = "";
        public string Table { get; init; } = "";
        public int Id { get; init; }
        public string Name { get; init; } = "";
        public string Kind { get; init; } = "";
        public string Field { get; init; } = "";
        public string Old { get; init; } = "";
        public string New { get; init; } = "";

        /// <summary>
        /// Зміна в полі, яке управління не заповнює (наприклад, «Найменування ПС»). Якщо увімкнено захист,
        /// така зміна не переноситься в склеєну базу.
        /// </summary>
        public bool IsForeign { get; init; }

        /// <summary>Чи потрапить зміна в склеєну базу.</summary>
        public bool IsApplied { get; init; } = true;

        /// <summary>Для таблиці перегляду: назва поля або «Новий рядок» / «Видалено».</summary>
        public string FieldText => Field.Length > 0 ? Field : Kind;

        public string Note => !IsForeign ? ""
            : IsApplied ? "Управління це поле не заповнює — перевірте"
            : "Управління це поле не заповнює — не переноситься";
    }

    /// <summary>Підсумок по одному ССП: чи надіслано файл і скільки рядків змінено.</summary>
    public class SspSummary
    {
        public string Ssp { get; init; } = "";
        public string Files { get; set; } = "";
        public int ChangedRows { get; set; }
        public bool Sent { get; set; }
    }

    public class ReviewResult
    {
        public List<ChangeRecord> Changes { get; } = new();
        public List<SspSummary> Summary { get; } = new();
    }

    /// <summary>Рядок підсумку перевірки: поле чи СП та кількість змінених рядків (з <see cref="Total"/>, якщо відомо).</summary>
    public record CheckStat(string Name, int Count, int Total, bool IsForeign)
    {
        public string CountText => Total > 0 ? $"{Count} з {Total}" : Count.ToString();
        public double Share => Total > 0 ? (double)Count / Total : 0;
    }

    /// <summary>Результат перевірки одного файлу управління (сторінка «Перевірка файлу»).</summary>
    public class FileCheckResult
    {
        public PieceAnalysis Analysis { get; init; } = null!;
        public ReviewResult Review { get; set; } = new();
        public bool HasOriginal { get; init; }
        /// <summary>Файл схожий на повну базу, а вихідну ще не обрано — можна запропонувати взяти його як вихідну.</summary>
        public bool IsOriginalCandidate { get; init; }

        public int TotalRows { get; set; }
        /// <summary>Рядків, у яких змінено хоч одне поле (без службових позначок форми).</summary>
        public int ChangedRows { get; set; }
        public int AddedRows { get; set; }
        public int DeletedRows { get; set; }
        /// <summary>Рядків зі змінами в полях, які управління не заповнює.</summary>
        public int ForeignEdits { get; set; }
        public List<CheckStat> ByField { get; } = new();
        public List<CheckStat> BySp { get; } = new();
    }
}
