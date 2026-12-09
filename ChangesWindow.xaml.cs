using System.Windows;
using TPDSSDataManager.Services;

namespace TPDSSDataManager
{
    /// <summary>Перегляд змін «було → стало» одного файлу управління (зі сторінки «Склейка»).</summary>
    public partial class ChangesWindow : Window
    {
        public string? InitialDirectory
        {
            get => Changes.InitialDirectory;
            set => Changes.InitialDirectory = value;
        }

        public ChangesWindow(ReviewResult review, string title, string subtitle, string exportName)
        {
            InitializeComponent();
            Title = title;
            TxtTitle.Text = title;
            TxtSubtitle.Text = subtitle;
            Changes.Show(review, exportName);
        }

        private void BtnClose_Click(object sender, RoutedEventArgs e) => Close();
    }
}
