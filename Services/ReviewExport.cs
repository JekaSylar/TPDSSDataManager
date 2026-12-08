namespace TPDSSDataManager.Services
{
    /// <summary>Вивантаження змін «було → стало» у книгу Excel для керівництва чи контролю.</summary>
    public static class ReviewExport
    {
        public static void Save(string path, ReviewResult review, bool includeSummary)
        {
            var sheets = new List<XlsxWriter.Sheet>();

            if (includeSummary)
            {
                var sum = new XlsxWriter.Sheet { Name = "Підсумок" }
                    .Col("ССП", 60).Col("Файл", 22).Col("Надіслано", 11).Col("Змінено рядків", 12);
                foreach (var s in review.Summary.Where(s => s.Ssp != "(без ССП)"))
                    sum.Add(s.Ssp, s.Files, s.Sent ? "так" : "НІ", s.Sent ? s.ChangedRows : null);
                sheets.Add(sum);
            }

            var ch = new XlsxWriter.Sheet { Name = "Зміни" }
                .Col("ССП", 40).Col("СП", 40).Col("Таблиця", 14).Col("Ідентифікатор", 12).Col("Найменування", 50)
                .Col("Що сталося", 12).Col("Поле", 22).Col("Було", 45).Col("Стало", 45).Col("Примітка", 30).Col("Файл", 18);
            foreach (var c in review.Changes)
                ch.Add(c.Ssp, c.Sp, c.Table, c.Id, c.Name, c.Kind, c.Field, c.Old, c.New, c.Note, c.File);
            sheets.Add(ch);

            XlsxWriter.Save(path, sheets);
        }
    }
}
