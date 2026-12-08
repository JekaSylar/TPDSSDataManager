using System.ComponentModel;
using System.Runtime.CompilerServices;

namespace TPDSSDataManager.Models
{
    public enum PieceStatus { Pending, Ok, Warning, Error, Excluded }

    /// <summary>
    /// Файл, що надіслало управління (рядок у списку склейки), та результат його аналізу.
    /// </summary>
    public class PieceItem : INotifyPropertyChanged
    {
        public string FilePath { get; init; } = "";

        /// <summary>Архів, з якого розпаковано файл (або null).</summary>
        public string? ArchiveName { get; init; }

        /// <summary>Що саме додав користувач: сам файл .accdb або архів, з якого його розпаковано.</summary>
        public string SourcePath { get; init; } = "";

        public string FileName => Path.GetFileName(FilePath);
        public string DisplayName => ArchiveName == null ? FileName : $"{FileName}  ← {ArchiveName}";
        public DateTime FileTime => File.Exists(FilePath) ? File.GetLastWriteTime(FilePath) : DateTime.MinValue;

        private bool _isIncluded = true;
        public bool IsIncluded { get => _isIncluded; set => Set(ref _isIncluded, value); }

        private PieceStatus _status = PieceStatus.Pending;
        public PieceStatus Status { get => _status; set { Set(ref _status, value); OnPropertyChanged(nameof(StatusText)); } }

        public string StatusText => Status switch
        {
            PieceStatus.Ok => "OK",
            PieceStatus.Warning => "Увага",
            PieceStatus.Error => "Помилка",
            PieceStatus.Excluded => "Пропуск",
            _ => "…"
        };

        private string _units = "аналіз...";
        /// <summary>Підрозділи (ССП), які містить файл.</summary>
        public string Units { get => _units; set => Set(ref _units, value); }

        private string _rowsText = "";
        public string RowsText { get => _rowsText; set => Set(ref _rowsText, value); }

        private string _changedText = "";
        public string ChangedText { get => _changedText; set => Set(ref _changedText, value); }

        private string _message = "";
        public string Message { get => _message; set => Set(ref _message, value); }

        private string _details = "";
        public string Details { get => _details; set => Set(ref _details, value); }
        public event PropertyChangedEventHandler? PropertyChanged;
        protected void OnPropertyChanged([CallerMemberName] string? name = null) => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));

        private void Set<T>(ref T field, T value, [CallerMemberName] string? name = null)
        {
            if (EqualityComparer<T>.Default.Equals(field, value)) return;
            field = value;
            OnPropertyChanged(name);
        }
    }

    /// <summary>Стан покриття одного ССП файлами від управлінь.</summary>
    public class CoverageItem
    {
        public string Ssp { get; init; } = "";
        public int TotalRows { get; init; }
        public int CoveredRows { get; init; }
        public string Files { get; init; } = "";
        /// <summary>Пояснення, чому для ССП немає файлу (наприклад, збіг номера з іншим управлінням).</summary>
        public string Note { get; init; } = "";
        /// <summary>Рядки без назви ССП не потрапляють у жоден файл — їх не очікуємо від управлінь.</summary>
        public bool IsUnassigned { get; init; }
        /// <summary>
        /// ССП, якого насправді немає (описка у вихідній базі): файлу для нього не було і не буде,
        /// тому його не очікуємо від управлінь і не вважаємо, що його «не надіслали».
        /// </summary>
        public bool IsDataError { get; init; }
        /// <summary>Чи очікуємо файл від цього ССП.</summary>
        public bool IsExpected => !IsUnassigned && !IsDataError;
        public bool IsComplete => !IsExpected || CoveredRows >= TotalRows;
        public bool IsMissing => IsExpected && CoveredRows == 0;
        public bool HasNote => Note.Length > 0;
        public string Icon => IsUnassigned ? "–" : IsDataError ? "!" : IsComplete ? "✓" : IsMissing ? "✕" : "◐";
        public string Info =>
            IsUnassigned ? $"{TotalRows} рядк. без назви ССП — залишаться як у вихідній базі"
            : IsDataError ? $"описка у вихідній базі ({TotalRows} рядк.) — файл не потрібен"
            : IsComplete ? Files
            : IsMissing ? $"не надіслано ({TotalRows} рядк.)"
            : $"{CoveredRows} з {TotalRows} рядк. · {Files}";
    }
}
