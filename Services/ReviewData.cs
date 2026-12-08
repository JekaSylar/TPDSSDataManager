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

        /// <summary>Для таблиці перегляду: назва поля або «Новий рядок» / «Видалено».</summary>
        public string FieldText => Field.Length > 0 ? Field : Kind;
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
}
