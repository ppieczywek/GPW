using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace ExcelStyler
{
    /// <summary>
    /// Grubość obramowania komórki.
    /// </summary>
    public enum BorderThickness
    {
        None,
        Thin,
        Thick
    }

    /// <summary>
    /// Wyrównanie poziome treści komórki.
    /// </summary>
    public enum CellHorizontalAlignment
    {
        /// <summary>Wyrównanie pozostaje bez zmian.</summary>
        Unchanged,
        Left,
        Center,
        Right
    }

    /// <summary>
    /// Modyfikuje style komórek (czcionka, tło, obramowanie) w istniejącym pliku .xlsx
    /// przy użyciu Open XML SDK (DocumentFormat.OpenXml).
    ///
    /// Zmieniany jest wyłącznie atrybut stylu komórki (StyleIndex). Wartości, formuły,
    /// typy danych, formaty liczbowe, wyrównanie i ochrona komórek pozostają bez zmian.
    /// </summary>
    /// <example>
    /// using (var styler = new ExcelCellStyler(@"C:\dane\raport.xlsx"))
    /// {
    ///     styler.ApplyStyle("Arkusz1", "B2:D10", "#FFFFFF", true, "#1F4E79", true, BorderThickness.Thin);
    ///     styler.ApplyStyle("Arkusz1", "A1", "FF0000", false, null, true, BorderThickness.Thick,
    ///                       CellHorizontalAlignment.Center, 25);
    ///     styler.SetColumnWidth("Arkusz1", "E1:G1", 12.5);
    /// } // zapis następuje przy Dispose()
    ///
    /// // albo jednorazowo:
    /// ExcelCellStyler.Apply(@"C:\dane\raport.xlsx", "Arkusz1", "A1:C3", "000000", true, "FFFF00", true, BorderThickness.Thin);
    /// </example>
    public sealed class ExcelCellStyler : IDisposable
    {
        private const int MaxColumns = 16384;     // XFD
        private const int MaxRows = 1048576;

        // Kolejność elementów wymagana przez schemat OOXML.
        private static readonly string[] FontChildOrder =
        {
            "b", "i", "strike", "condense", "extend", "outline", "shadow", "u",
            "vertAlign", "sz", "color", "name", "family", "charset", "scheme"
        };

        private static readonly string[] StylesheetChildOrder =
        {
            "numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs",
            "cellStyles", "dxfs", "tableStyles", "colors", "extLst"
        };

        private static readonly Regex CellRefRegex =
            new Regex(@"^\$?([A-Za-z]{1,3})\$?(\d{1,7})$", RegexOptions.Compiled);

        private SpreadsheetDocument _document;

        /// <summary>
        /// Otwiera istniejący plik Excel do edycji.
        /// </summary>
        public ExcelCellStyler(string filePath)
        {
            if (string.IsNullOrWhiteSpace(filePath))
                throw new ArgumentException("Nie podano ścieżki do pliku.", nameof(filePath));

            _document = SpreadsheetDocument.Open(filePath, true);
        }

        /// <summary>
        /// Jednorazowa modyfikacja: otwiera plik, zmienia styl wskazanych komórek i zapisuje plik.
        /// </summary>
        public static void Apply(
            string filePath,
            string sheetName,
            string cellRange,
            string fontColor,
            bool bold,
            string backgroundColor,
            bool hasBorder,
            BorderThickness borderThickness,
            CellHorizontalAlignment alignment = CellHorizontalAlignment.Unchanged,
            double? columnWidth = null)
        {
            using (var styler = new ExcelCellStyler(filePath))
            {
                styler.ApplyStyle(sheetName, cellRange, fontColor, bold, backgroundColor, hasBorder, borderThickness,
                                  alignment, columnWidth);
            }
        }

        /// <summary>
        /// Zmienia styl komórki lub zakresu komórek w podanym arkuszu.
        /// </summary>
        /// <param name="sheetName">Nazwa arkusza, np. "Arkusz1".</param>
        /// <param name="cellRange">
        /// Adres komórki lub zakresu: "A1", "B2:D10", "$A$1:$C$3".
        /// Można podać kilka obszarów rozdzielonych przecinkiem lub średnikiem: "A1:B2,D5".
        /// </param>
        /// <param name="fontColor">
        /// Kolor czcionki w zapisie szesnastkowym: "FF0000", "#FF0000" lub ARGB "FFFF0000".
        /// null lub pusty = kolor czcionki pozostaje bez zmian.
        /// </param>
        /// <param name="bold">Czy czcionka ma być pogrubiona.</param>
        /// <param name="backgroundColor">
        /// Kolor tła komórki (format jak dla fontColor).
        /// null lub pusty = tło pozostaje bez zmian.
        /// </param>
        /// <param name="hasBorder">Czy komórka ma mieć obramowanie (false = obramowanie usuwane).</param>
        /// <param name="borderThickness">Grubość obramowania: Thin, Thick lub None (None = brak obramowania).</param>
        /// <param name="alignment">
        /// Wyrównanie poziome treści: Left, Center, Right. Unchanged (domyślnie) = bez zmian.
        /// Wyrównanie pionowe, zawijanie tekstu i wcięcia zostają zachowane.
        /// </param>
        /// <param name="columnWidth">
        /// Szerokość kolumn objętych zakresem, w jednostkach jak w Excelu (liczba znaków, np. 20).
        /// null (domyślnie) = szerokość bez zmian.
        /// </param>
        public void ApplyStyle(
            string sheetName,
            string cellRange,
            string fontColor,
            bool bold,
            string backgroundColor,
            bool hasBorder,
            BorderThickness borderThickness,
            CellHorizontalAlignment alignment = CellHorizontalAlignment.Unchanged,
            double? columnWidth = null)
        {
            if (_document == null)
                throw new ObjectDisposedException(nameof(ExcelCellStyler));
            if (string.IsNullOrWhiteSpace(sheetName))
                throw new ArgumentException("Nie podano nazwy arkusza.", nameof(sheetName));
            if (string.IsNullOrWhiteSpace(cellRange))
                throw new ArgumentException("Nie podano adresu komórki lub zakresu.", nameof(cellRange));

            string fontArgb = NormalizeColor(fontColor, nameof(fontColor));
            string fillArgb = NormalizeColor(backgroundColor, nameof(backgroundColor));
            var areas = ParseRanges(cellRange);
            if (columnWidth.HasValue) ValidateWidth(columnWidth.Value, nameof(columnWidth));

            WorkbookPart workbookPart = _document.WorkbookPart
                ?? throw new InvalidOperationException("Plik nie zawiera skoroszytu.");
            WorksheetPart worksheetPart = GetWorksheetPart(workbookPart, sheetName);
            Worksheet worksheet = worksheetPart.Worksheet;
            SheetData sheetData = worksheet.GetFirstChild<SheetData>();
            if (sheetData == null)
            {
                sheetData = new SheetData();
                worksheet.AppendChild(sheetData);
            }

            Stylesheet stylesheet = EnsureStylesheet(workbookPart);

            // Nowa ramka jest taka sama dla wszystkich komórek – wyznaczamy ją raz.
            uint borderId = GetOrAppend(stylesheet.Borders, BuildBorder(hasBorder, borderThickness));
            uint? fillId = fillArgb == null ? (uint?)null : GetOrAppend(stylesheet.Fills, BuildSolidFill(fillArgb));

            // Pamięć podręczna: stary StyleIndex -> nowy StyleIndex (komórki o tym samym
            // stylu wyjściowym dostają ten sam nowy styl, bez duplikowania wpisów).
            var styleMap = new Dictionary<uint, uint>();

            NormalizeReferences(sheetData);

            foreach (var area in areas)
            {
                for (uint rowIndex = area.Row1; rowIndex <= area.Row2; rowIndex++)
                {
                    Row row = GetOrCreateRow(sheetData, rowIndex);

                    for (uint col = area.Col1; col <= area.Col2; col++)
                    {
                        Cell cell = GetOrCreateCell(worksheet, row, col, rowIndex);

                        uint oldStyle = cell.StyleIndex != null ? cell.StyleIndex.Value : 0u;
                        uint newStyle;
                        if (!styleMap.TryGetValue(oldStyle, out newStyle))
                        {
                            newStyle = CreateDerivedCellFormat(stylesheet, oldStyle, fontArgb, bold, fillId, borderId, alignment);
                            styleMap[oldStyle] = newStyle;
                        }

                        // Jedyna zmiana w komórce: indeks stylu. CellValue, CellFormula,
                        // DataType i InlineString pozostają nietknięte.
                        cell.StyleIndex = newStyle;
                    }
                }
            }

            if (columnWidth.HasValue)
            {
                foreach (var area in areas)
                    SetColumnWidthInternal(worksheet, area.Col1, area.Col2, columnWidth.Value);
            }

            UpdateCounts(stylesheet);
            stylesheet.Save();
            worksheet.Save();
        }

        /// <summary>
        /// Ustawia szerokość wszystkich kolumn objętych zakresem (np. "B2:D10" -> kolumny B, C, D).
        /// Zawartość i style komórek nie są zmieniane.
        /// </summary>
        /// <param name="sheetName">Nazwa arkusza.</param>
        /// <param name="cellRange">Adres komórki lub zakresu, np. "A1", "B1:D1", "A1:A5,F1".</param>
        /// <param name="width">Szerokość w jednostkach jak w Excelu (liczba znaków), 0–255.</param>
        public void SetColumnWidth(string sheetName, string cellRange, double width)
        {
            if (_document == null)
                throw new ObjectDisposedException(nameof(ExcelCellStyler));
            if (string.IsNullOrWhiteSpace(sheetName))
                throw new ArgumentException("Nie podano nazwy arkusza.", nameof(sheetName));
            if (string.IsNullOrWhiteSpace(cellRange))
                throw new ArgumentException("Nie podano adresu komórki lub zakresu.", nameof(cellRange));
            ValidateWidth(width, nameof(width));

            var areas = ParseRanges(cellRange);
            WorkbookPart workbookPart = _document.WorkbookPart
                ?? throw new InvalidOperationException("Plik nie zawiera skoroszytu.");
            Worksheet worksheet = GetWorksheetPart(workbookPart, sheetName).Worksheet;

            foreach (var area in areas)
                SetColumnWidthInternal(worksheet, area.Col1, area.Col2, width);

            worksheet.Save();
        }

        /// <summary>
        /// Zapisuje zmiany w pliku (wywoływane też automatycznie przy Dispose).
        /// </summary>
        public void Save()
        {
            if (_document == null)
                throw new ObjectDisposedException(nameof(ExcelCellStyler));
            _document.Save();
        }

        public void Dispose()
        {
            if (_document != null)
            {
                _document.Dispose(); // AutoSave = true -> zmiany zapisywane są do pliku
                _document = null;
            }
        }

        // ------------------------------------------------------------------
        //  Arkusz i komórki
        // ------------------------------------------------------------------

        private static WorksheetPart GetWorksheetPart(WorkbookPart workbookPart, string sheetName)
        {
            Sheet sheet = workbookPart.Workbook.Sheets?
                .Elements<Sheet>()
                .FirstOrDefault(s => s.Name != null &&
                                     string.Equals(s.Name.Value, sheetName, StringComparison.OrdinalIgnoreCase));

            if (sheet == null || sheet.Id == null)
                throw new ArgumentException($"Arkusz \"{sheetName}\" nie istnieje w pliku.", nameof(sheetName));

            var worksheetPart = workbookPart.GetPartById(sheet.Id.Value) as WorksheetPart;
            if (worksheetPart == null)
                throw new ArgumentException($"\"{sheetName}\" nie jest zwykłym arkuszem (np. jest arkuszem wykresu).", nameof(sheetName));

            return worksheetPart;
        }

        /// <summary>
        /// Atrybuty r (adres wiersza/komórki) są w OOXML opcjonalne. Uzupełniamy brakujące,
        /// żeby można było bezpiecznie wyszukiwać i wstawiać komórki. Nie zmienia to treści.
        /// </summary>
        private static void NormalizeReferences(SheetData sheetData)
        {
            uint lastRow = 0;
            foreach (Row row in sheetData.Elements<Row>())
            {
                if (row.RowIndex == null)
                    row.RowIndex = lastRow + 1;
                lastRow = row.RowIndex.Value;

                uint lastCol = 0;
                foreach (Cell cell in row.Elements<Cell>())
                {
                    if (cell.CellReference == null || string.IsNullOrEmpty(cell.CellReference.Value))
                    {
                        cell.CellReference = ColumnName(lastCol + 1) + row.RowIndex.Value.ToString(CultureInfo.InvariantCulture);
                    }
                    lastCol = ParseCellReference(cell.CellReference.Value).Column;
                }
            }
        }

        private static Row GetOrCreateRow(SheetData sheetData, uint rowIndex)
        {
            Row next = null;
            foreach (Row r in sheetData.Elements<Row>())
            {
                uint idx = r.RowIndex.Value;
                if (idx == rowIndex) return r;
                if (idx > rowIndex) { next = r; break; }
            }

            var row = new Row { RowIndex = rowIndex };
            if (next != null) sheetData.InsertBefore(row, next);
            else sheetData.AppendChild(row);
            return row;
        }

        private static Cell GetOrCreateCell(Worksheet worksheet, Row row, uint column, uint rowIndex)
        {
            Cell next = null;
            foreach (Cell c in row.Elements<Cell>())
            {
                uint col = ParseCellReference(c.CellReference.Value).Column;
                if (col == column) return c;
                if (col > column) { next = c; break; }
            }

            // Pusta komórka: dziedziczy styl wiersza lub kolumny, tak jak wyświetla ją Excel.
            var cell = new Cell
            {
                CellReference = ColumnName(column) + rowIndex.ToString(CultureInfo.InvariantCulture)
            };
            uint inherited = GetInheritedStyle(worksheet, row, column);
            if (inherited != 0) cell.StyleIndex = inherited;

            if (next != null) row.InsertBefore(cell, next);
            else row.AppendChild(cell);

            // "spans" to tylko podpowiedź optymalizacyjna – po dodaniu komórki usuwamy ją,
            // żeby nie była sprzeczna z zawartością wiersza.
            row.Spans = null;
            return cell;
        }

        private static uint GetInheritedStyle(Worksheet worksheet, Row row, uint column)
        {
            if (row.CustomFormat != null && row.CustomFormat.Value && row.StyleIndex != null)
                return row.StyleIndex.Value;

            Columns columns = worksheet.GetFirstChild<Columns>();
            if (columns != null)
            {
                foreach (Column c in columns.Elements<Column>())
                {
                    if (c.Min != null && c.Max != null && c.Min.Value <= column && column <= c.Max.Value)
                        return c.Style != null ? c.Style.Value : 0u;
                }
            }
            return 0u;
        }

        // ------------------------------------------------------------------
        //  Style
        // ------------------------------------------------------------------

        private static Stylesheet EnsureStylesheet(WorkbookPart workbookPart)
        {
            WorkbookStylesPart stylesPart = workbookPart.WorkbookStylesPart
                ?? workbookPart.AddNewPart<WorkbookStylesPart>();

            if (stylesPart.Stylesheet == null)
                stylesPart.Stylesheet = new Stylesheet();

            Stylesheet ss = stylesPart.Stylesheet;
            bool added = false;

            if (ss.Fonts == null) { ss.AppendChild(new Fonts()); added = true; }
            if (!ss.Fonts.Elements<Font>().Any())
                ss.Fonts.AppendChild(new Font(new FontSize { Val = 11 }, new FontName { Val = "Calibri" }));

            if (ss.Fills == null) { ss.AppendChild(new Fills()); added = true; }
            if (!ss.Fills.Elements<Fill>().Any())
            {
                // Dwa pierwsze wypełnienia są zarezerwowane przez Excela.
                ss.Fills.AppendChild(new Fill(new PatternFill { PatternType = PatternValues.None }));
                ss.Fills.AppendChild(new Fill(new PatternFill { PatternType = PatternValues.Gray125 }));
            }

            if (ss.Borders == null) { ss.AppendChild(new Borders()); added = true; }
            if (!ss.Borders.Elements<Border>().Any())
                ss.Borders.AppendChild(BuildBorder(false, BorderThickness.None));

            if (ss.CellStyleFormats == null) { ss.AppendChild(new CellStyleFormats()); added = true; }
            if (!ss.CellStyleFormats.Elements<CellFormat>().Any())
                ss.CellStyleFormats.AppendChild(new CellFormat { NumberFormatId = 0, FontId = 0, FillId = 0, BorderId = 0 });

            if (ss.CellFormats == null) { ss.AppendChild(new CellFormats()); added = true; }
            if (!ss.CellFormats.Elements<CellFormat>().Any())
                ss.CellFormats.AppendChild(new CellFormat { NumberFormatId = 0, FontId = 0, FillId = 0, BorderId = 0, FormatId = 0 });

            if (ss.CellStyles == null)
            {
                ss.AppendChild(new CellStyles(new CellStyle { Name = "Normal", FormatId = 0, BuiltinId = 0 }));
                added = true;
            }

            if (added) ReorderChildren(ss, StylesheetChildOrder);
            return ss;
        }

        /// <summary>
        /// Tworzy (lub odnajduje istniejący) format komórki oparty na dotychczasowym stylu komórki,
        /// z podmienioną czcionką, wypełnieniem i obramowaniem. Format liczbowy, wyrównanie
        /// i ochrona są kopiowane bez zmian.
        /// </summary>
        private static uint CreateDerivedCellFormat(
            Stylesheet ss, uint oldStyleIndex, string fontArgb, bool bold, uint? fillId, uint borderId,
            CellHorizontalAlignment alignment)
        {
            var cellFormats = ss.CellFormats.Elements<CellFormat>().ToList();
            CellFormat baseFormat = oldStyleIndex < cellFormats.Count ? cellFormats[(int)oldStyleIndex] : cellFormats[0];

            var newFormat = (CellFormat)baseFormat.CloneNode(true);

            // Czcionka – kopia dotychczasowej (zachowuje krój, rozmiar, kursywę itd.).
            var fonts = ss.Fonts.Elements<Font>().ToList();
            uint baseFontId = baseFormat.FontId != null ? baseFormat.FontId.Value : 0u;
            Font baseFont = baseFontId < fonts.Count ? fonts[(int)baseFontId] : fonts[0];
            Font newFont = BuildFont(baseFont, fontArgb, bold);
            newFormat.FontId = GetOrAppend(ss.Fonts, newFont);
            newFormat.ApplyFont = true;

            if (fillId.HasValue)
            {
                newFormat.FillId = fillId.Value;
                newFormat.ApplyFill = true;
            }
            else if (newFormat.FillId == null)
            {
                newFormat.FillId = 0;
            }

            newFormat.BorderId = borderId;
            newFormat.ApplyBorder = true;

            if (alignment != CellHorizontalAlignment.Unchanged)
            {
                // Zachowujemy istniejące ustawienia (pionowe wyrównanie, zawijanie, wcięcie),
                // zmieniamy tylko wyrównanie poziome. <alignment> musi być pierwszym dzieckiem <xf>.
                Alignment align = newFormat.GetFirstChild<Alignment>();
                if (align == null)
                {
                    align = new Alignment();
                    newFormat.PrependChild(align);
                }

                switch (alignment)
                {
                    case CellHorizontalAlignment.Left:
                        align.Horizontal = HorizontalAlignmentValues.Left;
                        break;
                    case CellHorizontalAlignment.Center:
                        align.Horizontal = HorizontalAlignmentValues.Center;
                        break;
                    default:
                        align.Horizontal = HorizontalAlignmentValues.Right;
                        break;
                }
                newFormat.ApplyAlignment = true;
            }

            if (newFormat.NumberFormatId == null) newFormat.NumberFormatId = 0;
            if (newFormat.FormatId == null) newFormat.FormatId = 0;

            return GetOrAppend(ss.CellFormats, newFormat);
        }

        private static Font BuildFont(Font baseFont, string argb, bool bold)
        {
            var font = (Font)baseFont.CloneNode(true);

            foreach (var b in font.Elements<Bold>().ToList()) b.Remove();
            if (bold) font.AppendChild(new Bold());

            if (argb != null)
            {
                foreach (var c in font.Elements<Color>().ToList()) c.Remove();
                font.AppendChild(new Color { Rgb = argb });
            }

            ReorderChildren(font, FontChildOrder);
            return font;
        }

        private static Fill BuildSolidFill(string argb)
        {
            return new Fill(
                new PatternFill(
                    new ForegroundColor { Rgb = argb },
                    new BackgroundColor { Indexed = 64U })
                { PatternType = PatternValues.Solid });
        }

        private static Border BuildBorder(bool hasBorder, BorderThickness thickness)
        {
            var left = new LeftBorder();
            var right = new RightBorder();
            var top = new TopBorder();
            var bottom = new BottomBorder();

            if (hasBorder && thickness != BorderThickness.None)
            {
                BorderStyleValues style = thickness == BorderThickness.Thick
                    ? BorderStyleValues.Thick
                    : BorderStyleValues.Thin;

                left.Style = style;   left.AppendChild(new Color { Auto = true });
                right.Style = style;  right.AppendChild(new Color { Auto = true });
                top.Style = style;    top.AppendChild(new Color { Auto = true });
                bottom.Style = style; bottom.AppendChild(new Color { Auto = true });
            }

            return new Border(left, right, top, bottom, new DiagonalBorder());
        }

        /// <summary>
        /// Zwraca indeks elementu identycznego z podanym (porównanie XML), a jeśli go nie ma –
        /// dopisuje element na końcu kolekcji i zwraca jego indeks.
        /// </summary>
        private static uint GetOrAppend<T>(OpenXmlCompositeElement collection, T element) where T : OpenXmlElement
        {
            string key = CanonicalKey(element);
            uint index = 0;
            foreach (T existing in collection.Elements<T>())
            {
                if (CanonicalKey(existing) == key) return index;
                index++;
            }
            collection.AppendChild(element);
            return index;
        }

        /// <summary>
        /// Klucz porównawczy elementu niezależny od prefiksów przestrzeni nazw
        /// i kolejności atrybutów (OuterXml różniłby się np. dla &lt;font&gt; i &lt;x:font&gt;).
        /// </summary>
        private static string CanonicalKey(OpenXmlElement element)
        {
            var sb = new System.Text.StringBuilder();
            AppendCanonical(element, sb);
            return sb.ToString();
        }

        private static void AppendCanonical(OpenXmlElement e, System.Text.StringBuilder sb)
        {
            sb.Append('<').Append(e.NamespaceUri).Append('|').Append(e.LocalName);
            foreach (var a in e.GetAttributes()
                               .Where(a => a.NamespaceUri != "http://www.w3.org/2000/xmlns/")
                               .OrderBy(a => a.NamespaceUri, StringComparer.Ordinal)
                               .ThenBy(a => a.LocalName, StringComparer.Ordinal))
            {
                sb.Append(' ').Append(a.NamespaceUri).Append('|').Append(a.LocalName)
                  .Append("=\"").Append(a.Value).Append('"');
            }
            sb.Append('>');
            if (e.HasChildren)
            {
                foreach (var child in e.ChildElements) AppendCanonical(child, sb);
            }
            else
            {
                sb.Append(e.InnerText);
            }
            sb.Append("</>");
        }

        private static void UpdateCounts(Stylesheet ss)
        {
            ss.Fonts.Count = (uint)ss.Fonts.Elements<Font>().Count();
            ss.Fills.Count = (uint)ss.Fills.Elements<Fill>().Count();
            ss.Borders.Count = (uint)ss.Borders.Elements<Border>().Count();
            ss.CellStyleFormats.Count = (uint)ss.CellStyleFormats.Elements<CellFormat>().Count();
            ss.CellFormats.Count = (uint)ss.CellFormats.Elements<CellFormat>().Count();
            if (ss.CellStyles != null)
                ss.CellStyles.Count = (uint)ss.CellStyles.Elements<CellStyle>().Count();
        }

        private static void ReorderChildren(OpenXmlCompositeElement parent, string[] order)
        {
            var children = parent.ChildElements.ToList();
            var sorted = children
                .Select((child, i) => new { child, i, pos = Array.IndexOf(order, child.LocalName) })
                .OrderBy(x => x.pos < 0 ? int.MaxValue : x.pos)
                .ThenBy(x => x.i)
                .Select(x => x.child)
                .ToList();

            foreach (var child in children) child.Remove();
            foreach (var child in sorted) parent.AppendChild(child);
        }

        // ------------------------------------------------------------------
        //  Szerokość kolumn
        // ------------------------------------------------------------------

        private static void ValidateWidth(double width, string paramName)
        {
            if (double.IsNaN(width) || width < 0 || width > 255)
                throw new ArgumentOutOfRangeException(paramName, "Szerokość kolumny musi mieścić się w zakresie 0–255.");
        }

        /// <summary>
        /// Przelicza szerokość widoczną w Excelu (liczba znaków) na wartość zapisywaną w pliku
        /// (która zawiera margines). Zakłada domyślną czcionkę Calibri 11 (cyfra = 7 px).
        /// </summary>
        private static double ToStoredWidth(double excelWidth)
        {
            if (excelWidth <= 0) return 0;
            const double maxDigitWidth = 7.0;
            return Math.Truncate((excelWidth * maxDigitWidth + 5) / maxDigitWidth * 256) / 256;
        }

        /// <summary>
        /// Ustawia szerokość kolumn col1..col2. Istniejące definicje &lt;col&gt; nachodzące na ten
        /// przedział są dzielone, tak aby kolumny spoza przedziału zachowały swoje ustawienia
        /// (szerokość, styl, ukrycie, grupowanie).
        /// </summary>
        private static void SetColumnWidthInternal(Worksheet worksheet, uint col1, uint col2, double excelWidth)
        {
            double stored = ToStoredWidth(excelWidth);

            Columns columns = worksheet.GetFirstChild<Columns>();
            if (columns == null)
            {
                columns = new Columns();
                SheetData sheetData = worksheet.GetFirstChild<SheetData>();
                if (sheetData != null) worksheet.InsertBefore(columns, sheetData);
                else worksheet.AppendChild(columns);
            }

            var result = new List<Column>();
            var covered = new List<KeyValuePair<uint, uint>>();

            foreach (Column c in columns.Elements<Column>().ToList())
            {
                uint min = c.Min != null ? c.Min.Value : 0u;
                uint max = c.Max != null ? c.Max.Value : min;

                if (max < col1 || min > col2)
                {
                    result.Add(c);
                    continue;
                }

                if (min < col1)
                {
                    var left = (Column)c.CloneNode(true);
                    left.Min = min; left.Max = col1 - 1;
                    result.Add(left);
                }

                var middle = (Column)c.CloneNode(true);
                middle.Min = Math.Max(min, col1);
                middle.Max = Math.Min(max, col2);
                middle.Width = stored;
                middle.CustomWidth = true;
                result.Add(middle);
                covered.Add(new KeyValuePair<uint, uint>(middle.Min.Value, middle.Max.Value));

                if (max > col2)
                {
                    var right = (Column)c.CloneNode(true);
                    right.Min = col2 + 1; right.Max = max;
                    result.Add(right);
                }
            }

            // Kolumny bez dotychczasowej definicji – nowe wpisy <col>.
            covered.Sort((a, b) => a.Key.CompareTo(b.Key));
            uint next = col1;
            foreach (var range in covered)
            {
                if (range.Key > next)
                    result.Add(NewColumn(next, range.Key - 1, stored));
                next = Math.Max(next, range.Value + 1);
            }
            if (next <= col2)
                result.Add(NewColumn(next, col2, stored));

            foreach (Column c in columns.Elements<Column>().ToList()) c.Remove();
            foreach (var c in result.OrderBy(c => c.Min != null ? c.Min.Value : 0u))
                columns.AppendChild(c);
        }

        private static Column NewColumn(uint min, uint max, double storedWidth)
        {
            return new Column { Min = min, Max = max, Width = storedWidth, CustomWidth = true };
        }

        // ------------------------------------------------------------------
        //  Kolory i adresy
        // ------------------------------------------------------------------

        /// <summary>
        /// "F00", "FF0000", "#FF0000", "FFFF0000" -> "FFFF0000" (ARGB). Pusty / null -> null.
        /// </summary>
        private static string NormalizeColor(string color, string paramName)
        {
            if (string.IsNullOrWhiteSpace(color)) return null;

            string hex = color.Trim().TrimStart('#');
            if (hex.Length == 3)
                hex = new string(new[] { hex[0], hex[0], hex[1], hex[1], hex[2], hex[2] });

            if (!Regex.IsMatch(hex, "^[0-9A-Fa-f]{6}([0-9A-Fa-f]{2})?$"))
                throw new ArgumentException(
                    $"Nieprawidłowy kolor \"{color}\". Użyj zapisu szesnastkowego, np. \"FF0000\" lub \"#FF0000\".", paramName);

            if (hex.Length == 6) hex = "FF" + hex;
            return hex.ToUpperInvariant();
        }

        private struct Area
        {
            public uint Col1, Row1, Col2, Row2;
        }

        private struct CellRef
        {
            public uint Column, Row;
        }

        private static List<Area> ParseRanges(string cellRange)
        {
            var result = new List<Area>();
            foreach (string part in cellRange.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries))
            {
                string p = part.Trim();
                if (p.Length == 0) continue;

                string[] corners = p.Split(':');
                if (corners.Length > 2)
                    throw new ArgumentException($"Nieprawidłowy zakres \"{p}\".", nameof(cellRange));

                CellRef a = ParseCellReference(corners[0].Trim());
                CellRef b = corners.Length == 2 ? ParseCellReference(corners[1].Trim()) : a;

                result.Add(new Area
                {
                    Col1 = Math.Min(a.Column, b.Column),
                    Col2 = Math.Max(a.Column, b.Column),
                    Row1 = Math.Min(a.Row, b.Row),
                    Row2 = Math.Max(a.Row, b.Row)
                });
            }

            if (result.Count == 0)
                throw new ArgumentException("Nie podano adresu komórki lub zakresu.", nameof(cellRange));
            return result;
        }

        private static CellRef ParseCellReference(string reference)
        {
            Match m = CellRefRegex.Match(reference ?? string.Empty);
            if (!m.Success)
                throw new ArgumentException($"Nieprawidłowy adres komórki \"{reference}\" (oczekiwano np. \"A1\" lub \"B2:D10\").");

            uint col = 0;
            foreach (char ch in m.Groups[1].Value.ToUpperInvariant())
                col = col * 26 + (uint)(ch - 'A' + 1);

            uint row = uint.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture);

            if (col < 1 || col > MaxColumns || row < 1 || row > MaxRows)
                throw new ArgumentException($"Adres komórki \"{reference}\" wykracza poza arkusz Excela.");

            return new CellRef { Column = col, Row = row };
        }

        private static string ColumnName(uint column)
        {
            string name = string.Empty;
            while (column > 0)
            {
                uint rem = (column - 1) % 26;
                name = (char)('A' + rem) + name;
                column = (column - 1) / 26;
            }
            return name;
        }
    }
}
