using System.ComponentModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using Microsoft.Win32;
using TPDSSDataManager.Services;

namespace TPDSSDataManager
{
    /// <summary>Таблиця змін «було → стало» одного файлу управління: пошук, фільтр за полем, вивантаження в Excel.</summary>
    public partial class ChangesView : UserControl
    {
        private const string AllFields = "(усі поля)";

        private ReviewResult _review = new();
        private string _exportName = "Зміни.xlsx";
        private ICollectionView? _changesView;

        /// <summary>Папка, яку пропонувати для збереження книги Excel.</summary>
        public string? InitialDirectory { get; set; }

        public ChangesView()
        {
            InitializeComponent();
        }

        /// <summary>Показує зміни; фільтр за полем скидається, пошук залишається.</summary>
        public void Show(ReviewResult review, string exportName, string emptyText = "Змін не виявлено")
        {
            _review = review;
            _exportName = exportName;
            _changesView = null; // поки заповнюємо фільтри, не перераховуємо

            var fields = review.Changes.Select(c => c.FieldText).Distinct()
                .OrderBy(f => f, StringComparer.CurrentCulture).ToList();
            CmbField.ItemsSource = new[] { AllFields }.Concat(fields).ToList();
            CmbField.SelectedIndex = 0;
            int foreign = review.Changes.Count(c => c.IsForeign);
            ChkOnlyForeign.IsChecked = false;
            ChkOnlyForeign.Visibility = foreign > 0 ? Visibility.Visible : Visibility.Collapsed;
            ChkOnlyForeign.Content = $"Лише «чужі» поля ({foreign})";
            BtnExport.IsEnabled = review.Changes.Count > 0;
            TxtEmpty.Text = emptyText;

            _changesView = CollectionViewSource.GetDefaultView(review.Changes);
            _changesView.Filter = FilterChange;
            GridChanges.ItemsSource = _changesView;
            UpdateCount();
        }

        /// <summary>Показує лише зміни вказаного поля (або всі, якщо null).</summary>
        public void FilterByField(string? field)
        {
            if (CmbField.ItemsSource is not List<string> items) return;
            CmbField.SelectedItem = field != null && items.Contains(field) ? field : AllFields;
        }

        private bool FilterChange(object o)
        {
            if (o is not ChangeRecord c) return false;
            if (ChkHideTech.IsChecked == true && Dao.ServiceFields.Contains(c.Field)) return false;
            if (ChkOnlyForeign.IsChecked == true && !c.IsForeign) return false;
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
            if (_changesView == null) return;
            int shown = _changesView.Cast<object>().Count();
            int rows = _changesView.Cast<ChangeRecord>().Select(c => (c.Table, c.Id)).Distinct().Count();
            TxtChangesCount.Text = _review.Changes.Count == 0 ? ""
                : shown == _review.Changes.Count ? $"{shown} змін у {rows} рядках"
                : $"показано {shown} з {_review.Changes.Count} змін ({rows} рядків)";
            TxtEmpty.Visibility = _review.Changes.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
        }

        private void BtnExport_Click(object sender, RoutedEventArgs e)
        {
            var owner = Window.GetWindow(this);
            var dlg = new SaveFileDialog
            {
                Filter = "Книга Excel (*.xlsx)|*.xlsx",
                FileName = _exportName,
                Title = "Куди зберегти?"
            };
            if (InitialDirectory != null && Directory.Exists(InitialDirectory)) dlg.InitialDirectory = InitialDirectory;
            if (dlg.ShowDialog(owner) != true) return;
            try
            {
                ReviewExport.Save(dlg.FileName, _review, includeSummary: false);
                AppLog.Info("Excel", $"Зміни ({_review.Changes.Count}) збережено в {Path.GetFileName(dlg.FileName)}", dlg.FileName);
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(dlg.FileName) { UseShellExecute = true });
            }
            catch (Exception ex)
            {
                AppLog.Error("Excel", "Не вдалося зберегти книгу Excel: " + ex.Message, ex);
                MessageBox.Show(ex.Message, "Не вдалося зберегти", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
    }
}
