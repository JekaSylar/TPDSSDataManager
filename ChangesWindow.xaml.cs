using System.ComponentModel;
using System.Windows;
using System.Windows.Data;
using Microsoft.Win32;
using TPDSSDataManager.Services;

namespace TPDSSDataManager
{
    /// <summary>Перегляд змін «було → стало» та незаповнених рядків одного файлу управління.</summary>
    public partial class ChangesWindow : Window
    {
        /// <summary>Поля, які форма управління змінює сама — у перегляді за замовчуванням приховані.</summary>
        private static readonly HashSet<string> TechFields = new(StringComparer.OrdinalIgnoreCase)
        {
            "update_date", "Змінено", "Ким змінено", "Створено", "Ким створено", "Тип вмісту", "Ідентифікатор екземпляра робочого процесу"
        };

        private const string AllFields = "(усі поля)";

        private readonly ReviewResult _review;
        private readonly string _exportName;
        private readonly ICollectionView _changesView;

        public string? InitialDirectory { get; set; }

        public ChangesWindow(ReviewResult review, string title, string subtitle, string exportName)
        {
            InitializeComponent();
            _review = review;
            _exportName = exportName;
            Title = title;
            TxtTitle.Text = title;
            TxtSubtitle.Text = subtitle;

            _changesView = CollectionViewSource.GetDefaultView(review.Changes);
            _changesView.Filter = FilterChange;
            GridChanges.ItemsSource = _changesView;

            var fields = review.Changes.Select(c => c.FieldText).Distinct()
                .OrderBy(f => f, StringComparer.CurrentCulture).ToList();
            CmbField.ItemsSource = new[] { AllFields }.Concat(fields).ToList();
            CmbField.SelectedIndex = 0;
            BtnExport.IsEnabled = review.Changes.Count > 0;
            UpdateCount();
        }

        private bool FilterChange(object o)
        {
            if (o is not ChangeRecord c) return false;
            if (ChkHideTech.IsChecked == true && TechFields.Contains(c.Field)) return false;
            if (CmbField.SelectedItem is string f && f != AllFields && c.FieldText != f) return false;
            string q = TxtSearch.Text.Trim();
            if (q.Length == 0) return true;
            return c.Id.ToString() == q
                   || c.Name.Contains(q, StringComparison.CurrentCultureIgnoreCase)
                   || c.Sp.Contains(q, StringComparison.CurrentCultureIgnoreCase)
                   || c.Old.Contains(q, StringComparison.CurrentCultureIgnoreCase)
                   || c.New.Contains(q, StringComparison.CurrentCultureIgnoreCase);
        }

        private void Filter_Changed(object sender, RoutedEventArgs e)
        {
            if (_changesView == null) return;
            _changesView.Refresh();
            UpdateCount();
        }

        private void UpdateCount()
        {
            int shown = _changesView.Cast<object>().Count();
            int rows = _changesView.Cast<ChangeRecord>().Select(c => (c.Table, c.Id)).Distinct().Count();
            TxtChangesCount.Text = _review.Changes.Count == 0 ? "змін немає"
                : shown == _review.Changes.Count ? $"{shown} змін у {rows} рядках"
                : $"показано {shown} з {_review.Changes.Count} змін ({rows} рядків)";
        }

        private void BtnExport_Click(object sender, RoutedEventArgs e)
        {
            var dlg = new SaveFileDialog
            {
                Filter = "Книга Excel (*.xlsx)|*.xlsx",
                FileName = _exportName,
                Title = "Куди зберегти?"
            };
            if (InitialDirectory != null && Directory.Exists(InitialDirectory)) dlg.InitialDirectory = InitialDirectory;
            if (dlg.ShowDialog(this) != true) return;
            try
            {
                ReviewExport.Save(dlg.FileName, _review, includeSummary: false);
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(dlg.FileName) { UseShellExecute = true });
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, ex.Message, "Не вдалося зберегти", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void BtnClose_Click(object sender, RoutedEventArgs e) => Close();
    }
}
