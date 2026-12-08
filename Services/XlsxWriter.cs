using System.Globalization;
using System.IO.Compression;
using System.Security;
using System.Text;

namespace TPDSSDataManager.Services
{
    /// <summary>
    /// Мінімальний запис книги Excel (.xlsx) без сторонніх бібліотек: кілька аркушів,
    /// жирний закріплений заголовок, автофільтр, ширина колонок, перенос тексту.
    /// </summary>
    public static class XlsxWriter
    {
        public sealed class Sheet
        {
            public string Name { get; init; } = "Аркуш";
            public List<(string Header, double Width)> Columns { get; } = new();
            public List<object?[]> Rows { get; } = new();

            public Sheet Col(string header, double width) { Columns.Add((header, width)); return this; }
            public void Add(params object?[] values) => Rows.Add(values);
        }

        public static void Save(string path, IReadOnlyList<Sheet> sheets)
        {
            string tmp = path + ".tmp";
            using (var fs = new FileStream(tmp, FileMode.Create, FileAccess.Write))
            using (var zip = new ZipArchive(fs, ZipArchiveMode.Create))
            {
                Write(zip, "[Content_Types].xml", ContentTypes(sheets.Count));
                Write(zip, "_rels/.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>" +
                    "</Relationships>");
                Write(zip, "xl/workbook.xml", Workbook(sheets));
                Write(zip, "xl/_rels/workbook.xml.rels", WorkbookRels(sheets.Count));
                Write(zip, "xl/styles.xml", Styles);
                for (int i = 0; i < sheets.Count; i++)
                    Write(zip, $"xl/worksheets/sheet{i + 1}.xml", Worksheet(sheets[i]));
            }
            File.Move(tmp, path, overwrite: true);
        }

        private static void Write(ZipArchive zip, string name, string content)
        {
            var entry = zip.CreateEntry(name, CompressionLevel.Optimal);
            using var w = new StreamWriter(entry.Open(), new UTF8Encoding(false));
            w.Write(content);
        }

        private static string SafeSheetName(string name, int index)
        {
            var sb = new StringBuilder();
            foreach (char c in name) if ("[]:*?/\\".IndexOf(c) < 0) sb.Append(c);
            string s = sb.ToString().Trim('\'').Trim();
            if (s.Length == 0) s = $"Аркуш{index + 1}";
            return s.Length > 31 ? s[..31] : s;
        }

        private static string ContentTypes(int count)
        {
            var sb = new StringBuilder();
            sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            sb.Append("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">");
            sb.Append("<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>");
            sb.Append("<Default Extension=\"xml\" ContentType=\"application/xml\"/>");
            sb.Append("<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>");
            sb.Append("<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>");
            for (int i = 1; i <= count; i++)
                sb.Append($"<Override PartName=\"/xl/worksheets/sheet{i}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>");
            sb.Append("</Types>");
            return sb.ToString();
        }

        private static string Workbook(IReadOnlyList<Sheet> sheets)
        {
            var sb = new StringBuilder();
            sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            sb.Append("<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheets>");
            for (int i = 0; i < sheets.Count; i++)
                sb.Append($"<sheet name=\"{Esc(SafeSheetName(sheets[i].Name, i))}\" sheetId=\"{i + 1}\" r:id=\"rId{i + 1}\"/>");
            sb.Append("</sheets><definedNames>");
            for (int i = 0; i < sheets.Count; i++)
            {
                var s = sheets[i];
                if (s.Columns.Count == 0) continue;
                string name = SafeSheetName(s.Name, i).Replace("'", "''");
                sb.Append($"<definedName name=\"_xlnm._FilterDatabase\" localSheetId=\"{i}\" hidden=\"1\">{Esc($"'{name}'!$A$1:${ColName(s.Columns.Count - 1)}${s.Rows.Count + 1}")}</definedName>");
            }
            sb.Append("</definedNames></workbook>");
            return sb.ToString();
        }

        private static string WorkbookRels(int count)
        {
            var sb = new StringBuilder();
            sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            sb.Append("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
            for (int i = 1; i <= count; i++)
                sb.Append($"<Relationship Id=\"rId{i}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet{i}.xml\"/>");
            sb.Append($"<Relationship Id=\"rId{count + 1}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>");
            sb.Append("</Relationships>");
            return sb.ToString();
        }

        // Стилі: 0 — звичайна клітинка (перенос, по верхньому краю), 1 — заголовок
        private const string Styles =
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
            "<fonts count=\"2\"><font><sz val=\"10\"/><name val=\"Calibri\"/></font><font><b/><sz val=\"10\"/><name val=\"Calibri\"/></font></fonts>" +
            "<fills count=\"3\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill>" +
            "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFDDE6F5\"/><bgColor indexed=\"64\"/></patternFill></fill></fills>" +
            "<borders count=\"2\"><border><left/><right/><top/><bottom/><diagonal/></border>" +
            "<border><left/><right/><top/><bottom style=\"thin\"><color rgb=\"FF9AA9C2\"/></bottom><diagonal/></border></borders>" +
            "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>" +
            "<cellXfs count=\"2\">" +
            "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyAlignment=\"1\"><alignment vertical=\"top\" wrapText=\"1\"/></xf>" +
            "<xf numFmtId=\"0\" fontId=\"1\" fillId=\"2\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment vertical=\"center\" wrapText=\"1\"/></xf>" +
            "</cellXfs>" +
            "<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles>" +
            "</styleSheet>";

        private static string Worksheet(Sheet s)
        {
            var sb = new StringBuilder();
            sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            sb.Append("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");
            sb.Append("<sheetViews><sheetView workbookViewId=\"0\"><pane ySplit=\"1\" topLeftCell=\"A2\" activePane=\"bottomLeft\" state=\"frozen\"/></sheetView></sheetViews>");
            if (s.Columns.Count > 0)
            {
                sb.Append("<cols>");
                for (int c = 0; c < s.Columns.Count; c++)
                    sb.Append($"<col min=\"{c + 1}\" max=\"{c + 1}\" width=\"{s.Columns[c].Width.ToString(CultureInfo.InvariantCulture)}\" customWidth=\"1\"/>");
                sb.Append("</cols>");
            }
            sb.Append("<sheetData>");
            sb.Append("<row r=\"1\">");
            for (int c = 0; c < s.Columns.Count; c++) Cell(sb, c, 1, s.Columns[c].Header, 1);
            sb.Append("</row>");
            for (int r = 0; r < s.Rows.Count; r++)
            {
                sb.Append($"<row r=\"{r + 2}\">");
                var row = s.Rows[r];
                for (int c = 0; c < row.Length; c++) Cell(sb, c, r + 2, row[c], 0);
                sb.Append("</row>");
            }
            sb.Append("</sheetData>");
            if (s.Columns.Count > 0)
                sb.Append($"<autoFilter ref=\"A1:{ColName(s.Columns.Count - 1)}{s.Rows.Count + 1}\"/>");
            sb.Append("</worksheet>");
            return sb.ToString();
        }

        private static void Cell(StringBuilder sb, int col, int row, object? value, int style)
        {
            string r = ColName(col) + row;
            switch (value)
            {
                case null:
                    return;
                case int or long or double or decimal or float:
                    sb.Append($"<c r=\"{r}\" s=\"{style}\"><v>{Convert.ToString(value, CultureInfo.InvariantCulture)}</v></c>");
                    return;
                default:
                    string text = Clean(Convert.ToString(value, CultureInfo.CurrentCulture) ?? "");
                    if (text.Length == 0) return;
                    sb.Append($"<c r=\"{r}\" s=\"{style}\" t=\"inlineStr\"><is><t xml:space=\"preserve\">{Esc(text)}</t></is></c>");
                    return;
            }
        }

        /// <summary>Прибирає недопустимі в XML символи та обрізає до ліміту клітинки Excel.</summary>
        private static string Clean(string s)
        {
            var sb = new StringBuilder(s.Length);
            foreach (char c in s)
                if (c == '\t' || c == '\n' || c == '\r' || (c >= 0x20 && c != 0xFFFE && c != 0xFFFF)) sb.Append(c);
            string t = sb.ToString();
            return t.Length > 32000 ? t[..32000] + "…" : t;
        }

        private static string Esc(string s) => SecurityElement.Escape(s) ?? "";

        private static string ColName(int index)
        {
            string name = "";
            for (int n = index + 1; n > 0; n = (n - 1) / 26) name = (char)('A' + (n - 1) % 26) + name;
            return name;
        }
    }
}
