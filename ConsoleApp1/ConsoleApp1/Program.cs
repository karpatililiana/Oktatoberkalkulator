using ClosedXML.Excel;
using System.Globalization;
using System.Text;

class Program
{
    class OraAdat
    {
        public DateTime Datum { get; set; }
        public string Pedagogus { get; set; } = "";
        public string Osztaly { get; set; } = "";
        public string Tantargy { get; set; } = "";
    }

    static readonly CultureInfo Hu = new CultureInfo("hu-HU");

    static void Main()
    {
        Console.OutputEncoding = Encoding.UTF8;

        Console.WriteLine("====================================");
        Console.WriteLine("       PEDAGÓGUS BÉRKALKULÁTOR");
        Console.WriteLine("====================================");

        Console.Write("Forrás Excel fájl elérési útja: ");
        string inputFile = (Console.ReadLine() ?? "").Trim().Trim('"');

        if (!File.Exists(inputFile))
        {
            Console.WriteLine("Hiba: A megadott fájl nem található!");
            Console.ReadLine();
            return;
        }

        Console.Write("Bruttó órabér (Ft/óra): ");

        if (!TryParseOraber(Console.ReadLine(), out decimal oraber))
        {
            Console.WriteLine("Hibás órabér!");
            Console.ReadLine();
            return;
        }

        string outputFile = Path.Combine(
            Path.GetDirectoryName(Path.GetFullPath(inputFile))!,
            "Pedagogus_berkimutatas.xlsx"
        );

        try
        {
            // Akkor is megnyitható, ha a fájl nyitva van Excelben
            using var stream = new FileStream(
                inputFile, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            using var workbook = new XLWorkbook(stream);

            var worksheet = workbook.Worksheet(1);
            var headerRow = worksheet.Row(1);

            var columns = new Dictionary<string, int>();

            foreach (var cell in headerRow.CellsUsed())
            {
                string header = Normalizal(cell.GetString());

                if (!string.IsNullOrWhiteSpace(header))
                    columns[header] = cell.Address.ColumnNumber;
            }

            int datumCol = KeresOszlop(columns, "ora kezdete");
            int eredetiCol = KeresOszlop(columns, "eredeti pedagogus");
            int helyettesCol = KeresOszlop(columns, "helyettesito pedagogus");
            int osztalyCol = KeresOszlop(columns, "osztaly csoport");
            int tantargyCol = KeresOszlop(columns, "tantargy");
            int statuszCol = KeresOszlop(columns, "elmaradt megtartott tanora");

            var orak = new List<OraAdat>();

            foreach (var row in worksheet.RowsUsed().Skip(1))
            {
                string statusz = Normalizal(GetCell(row, statuszCol));

                if (!statusz.Contains("megtartott") || statusz.Contains("elmaradt"))
                    continue;

                string eredeti = GetCell(row, eredetiCol);
                string helyettes = GetCell(row, helyettesCol);

                if (helyettes == "-")
                    helyettes = "";

                string pedagogus = !string.IsNullOrWhiteSpace(helyettes)
                    ? helyettes
                    : eredeti;

                if (string.IsNullOrWhiteSpace(pedagogus))
                    continue;

                orak.Add(new OraAdat
                {
                    Datum = GetDate(row.Cell(datumCol), row.RowNumber()),
                    Pedagogus = pedagogus,
                    Osztaly = GetCell(row, osztalyCol),
                    Tantargy = GetCell(row, tantargyCol)
                });
            }

            if (orak.Count == 0)
            {
                Console.WriteLine("Nem található elszámolható megtartott óra!");
                Console.ReadLine();
                return;
            }

            var huComparer = StringComparer.Create(Hu, true);

            // Tantárgyanként egy véletlenszerű pasztellszín
            var tantargySzinek = TantargySzinekGeneralasa(
                orak.Select(x => x.Tantargy), huComparer);

            using var resultWorkbook = new XLWorkbook();

            var resultSheet = resultWorkbook.Worksheets.Add("Bérkimutatás");

            int currentRow = 1;

            resultSheet.Range(currentRow, 1, currentRow, 7).Merge();

            resultSheet.Cell(currentRow, 1).Value =
                "A FELNŐTTEK OKTATÁSÁBAN MEGTARTOTT TANÍTÁSI ÓRÁK KIMUTATÁSA";

            resultSheet.Cell(currentRow, 1).Style.Font.Bold = true;
            resultSheet.Cell(currentRow, 1).Style.Font.FontSize = 16;
            resultSheet.Cell(currentRow, 1).Style.Alignment.Horizontal =
                XLAlignmentHorizontalValues.Center;
            resultSheet.Cell(currentRow, 1).Style.Alignment.Vertical =
                XLAlignmentVerticalValues.Center;

            resultSheet.Row(currentRow).Height = 30;

            currentRow += 2;

            decimal teljesOsszeg = 0;
            int teljesOraszam = 0;

            var pedagogusCsoportok = orak
                .GroupBy(x => x.Pedagogus)
                .OrderBy(x => x.Key, huComparer)
                .ToList();

            string[] fejlec =
            {
                "Oktató neve",
                "Osztály és csoport",
                "Tantárgy (téma)",
                "Ellátott órák száma",
                "Időpontja",
                "Összes óra",
                "Fizetendő bruttó (Ft)"
            };

            for (int i = 0; i < fejlec.Length; i++)
            {
                var cell = resultSheet.Cell(currentRow, i + 1);
                cell.Value = fejlec[i];

                cell.Style.Fill.BackgroundColor = XLColor.FromHtml("#EF9675");
                cell.Style.Font.Bold = true;
                cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                cell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                cell.Style.Alignment.WrapText = true;
                cell.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            }

            resultSheet.Row(currentRow).Height = 42;
            currentRow++;

            foreach (var pedagogusGroup in pedagogusCsoportok)
            {
                string pedagogus = pedagogusGroup.Key;

                var csoportok = pedagogusGroup
                    .GroupBy(x => new { x.Osztaly, x.Tantargy })
                    .OrderBy(x => x.Key.Osztaly, huComparer)
                    .ThenBy(x => x.Key.Tantargy, huComparer)
                    .ToList();

                int kezdoSor = currentRow;
                int pedagOraszam = 0;

                foreach (var csoport in csoportok)
                {
                    var datumok = csoport
                        .Select(x => x.Datum)
                        .OrderBy(x => x)
                        .ToList();

                    int oraszam = datumok.Count;
                    pedagOraszam += oraszam;

                    resultSheet.Cell(currentRow, 2).Value = csoport.Key.Osztaly;
                    resultSheet.Cell(currentRow, 3).Value = csoport.Key.Tantargy;
                    resultSheet.Cell(currentRow, 4).Value = oraszam;

                    var datumCsoportok = datumok
                        .GroupBy(d => d.Date)
                        .OrderBy(g => g.Key)
                        .ToList();

                    resultSheet.Cell(currentRow, 5).Value =
                        string.Join("\n", datumCsoportok.Select(g =>
                            $"{g.Key:yyyy.MM.dd} {g.Count()} óra"));

                    resultSheet.Cell(currentRow, 5).Style.Alignment.WrapText = true;

                    resultSheet.Row(currentRow).Height =
                        Math.Max(35, datumCsoportok.Count * 18);

                    resultSheet.Cell(currentRow, 4).Style.Alignment.Horizontal =
                        XLAlignmentHorizontalValues.Center;

                    // A sor színét a tantárgy határozza meg
                    var szin = tantargySzinek[Normalizal(csoport.Key.Tantargy)];

                    var adatsor = resultSheet.Range(currentRow, 2, currentRow, 5);

                    adatsor.Style.Fill.BackgroundColor = szin;
                    adatsor.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                    adatsor.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
                    adatsor.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;

                    currentRow++;
                }

                int vegsoSor = currentRow - 1;

                if (vegsoSor >= kezdoSor)
                {
                    decimal pedagOsszeg = pedagOraszam * oraber;

                    var nevTartomany = resultSheet.Range(kezdoSor, 1, vegsoSor, 1);
                    var oraTartomany = resultSheet.Range(kezdoSor, 6, vegsoSor, 6);
                    var bruttoTartomany = resultSheet.Range(kezdoSor, 7, vegsoSor, 7);

                    // Összevonás csak akkor, ha több sor van
                    if (vegsoSor > kezdoSor)
                    {
                        nevTartomany.Merge();
                        oraTartomany.Merge();
                        bruttoTartomany.Merge();
                    }

                    resultSheet.Cell(kezdoSor, 1).Value = pedagogus;
                    resultSheet.Cell(kezdoSor, 6).Value = pedagOraszam;
                    resultSheet.Cell(kezdoSor, 7).Value = pedagOsszeg;

                    FormazOsszevontTartomany(nevTartomany);
                    FormazOsszevontTartomany(oraTartomany);
                    FormazOsszevontTartomany(bruttoTartomany);

                    resultSheet.Cell(kezdoSor, 1).Style.Font.Bold = true;
                    resultSheet.Cell(kezdoSor, 1).Style.Alignment.WrapText = true;
                    resultSheet.Cell(kezdoSor, 6).Style.Font.Bold = true;
                    resultSheet.Cell(kezdoSor, 7).Style.Font.Bold = true;
                    resultSheet.Cell(kezdoSor, 7).Style.NumberFormat.Format = "#,##0";

                    teljesOraszam += pedagOraszam;
                    teljesOsszeg += pedagOsszeg;
                }
            }

            // Mindösszesen – csak egyszer
            resultSheet.Range(currentRow, 1, currentRow, 5).Merge();

            resultSheet.Cell(currentRow, 1).Value = "MINDÖSSZESEN";
            resultSheet.Cell(currentRow, 6).Value = teljesOraszam;
            resultSheet.Cell(currentRow, 7).Value = teljesOsszeg;
            resultSheet.Cell(currentRow, 7).Style.NumberFormat.Format = "#,##0";

            var osszesenSor = resultSheet.Range(currentRow, 1, currentRow, 7);
            osszesenSor.Style.Font.Bold = true;
            osszesenSor.Style.Font.FontSize = 12;
            osszesenSor.Style.Fill.BackgroundColor = XLColor.FromHtml("#F4B183");
            osszesenSor.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;

            for (int col = 1; col <= 7; col++)
            {
                resultSheet.Cell(currentRow, col).Style.Border.OutsideBorder =
                    XLBorderStyleValues.Thin;
            }

            currentRow += 2;

            resultSheet.Cell(currentRow, 1).Value = "Bruttó órabér:";
            resultSheet.Cell(currentRow, 1).Style.Font.Bold = true;

            resultSheet.Cell(currentRow, 2).Value = oraber;
            resultSheet.Cell(currentRow, 2).Style.NumberFormat.Format =
                "#,##0 \"Ft/óra\"";

            resultSheet.Column(1).Width = 22;
            resultSheet.Column(2).Width = 20;
            resultSheet.Column(3).Width = 28;
            resultSheet.Column(4).Width = 17;
            resultSheet.Column(5).Width = 30;
            resultSheet.Column(6).Width = 15;
            resultSheet.Column(7).Width = 23;

            resultSheet.SheetView.FreezeRows(3);

            resultSheet.PageSetup.PageOrientation = XLPageOrientation.Landscape;
            resultSheet.PageSetup.FitToPages(1, 0);
            resultSheet.PageSetup.SetRowsToRepeatAtTop(1, 3);

            resultSheet.ShowGridLines = false;

            resultWorkbook.SaveAs(outputFile);

            Console.WriteLine();
            Console.WriteLine("====================================");
            Console.WriteLine("        KIMUTATÁS ELKÉSZÜLT");
            Console.WriteLine("====================================");

            Console.WriteLine($"Pedagógusok száma: {pedagogusCsoportok.Count}");
            Console.WriteLine($"Megtartott órák: {teljesOraszam}");
            Console.WriteLine($"Órabér: {oraber:N0} Ft");
            Console.WriteLine($"Teljes bruttó összeg: {teljesOsszeg:N0} Ft");

            Console.WriteLine();
            Console.WriteLine("Mentés helye:");
            Console.WriteLine(outputFile);
        }
        catch (IOException ex)
        {
            Console.WriteLine("Fájlhiba (zárolva van a kimeneti fájl az Excelben?):");
            Console.WriteLine(ex.Message);
        }
        catch (Exception ex)
        {
            Console.WriteLine("Hiba történt:");
            Console.WriteLine(ex.Message);
        }

        Console.WriteLine();
        Console.WriteLine("Kilépéshez nyomj Entert!");
        Console.ReadLine();
    }

    // Minden különböző tantárgyhoz egy véletlenszerű, de egymástól jól
    // elkülönülő pasztellszín (a kulcs a normalizált tantárgynév)
    static Dictionary<string, XLColor> TantargySzinekGeneralasa(
        IEnumerable<string> tantargyak, StringComparer comparer)
    {
        var rnd = new Random();
        var szinek = new Dictionary<string, XLColor>();

        var egyediek = tantargyak
            .GroupBy(t => Normalizal(t))
            .Select(g => g.First())
            .OrderBy(t => t, comparer)
            .ToList();

        // Véletlen kezdőszín, majd az aranymetszés szögével léptetünk,
        // így a szomszédos tantárgyak színei is jól eltérnek
        double hue = rnd.NextDouble() * 360.0;

        foreach (var tantargy in egyediek)
        {
            hue = (hue + 137.508) % 360.0;

            double telitettseg = 0.55 + rnd.NextDouble() * 0.30;  // 0.55 – 0.85
            double vilagossag = 0.78 + rnd.NextDouble() * 0.10;   // 0.78 – 0.88

            szinek[Normalizal(tantargy)] = HslSzin(hue, telitettseg, vilagossag);
        }

        return szinek;
    }

    static XLColor HslSzin(double h, double s, double l)
    {
        double c = (1 - Math.Abs(2 * l - 1)) * s;
        double x = c * (1 - Math.Abs((h / 60.0) % 2 - 1));
        double m = l - c / 2;

        double r, g, b;

        if (h < 60) { r = c; g = x; b = 0; }
        else if (h < 120) { r = x; g = c; b = 0; }
        else if (h < 180) { r = 0; g = c; b = x; }
        else if (h < 240) { r = 0; g = x; b = c; }
        else if (h < 300) { r = x; g = 0; b = c; }
        else { r = c; g = 0; b = x; }

        return XLColor.FromArgb(
            (int)Math.Round((r + m) * 255),
            (int)Math.Round((g + m) * 255),
            (int)Math.Round((b + m) * 255));
    }

    // Órabér beolvasása: "5000", "5 000 Ft", "5.000", "5000,5"
    static bool TryParseOraber(string? input, out decimal value)
    {
        value = 0;

        if (string.IsNullOrWhiteSpace(input))
            return false;

        string s = new string(
            input.Where(c => char.IsDigit(c) || c == ',' || c == '.').ToArray());

        if (s.Contains(','))
        {
            s = s.Replace(".", "").Replace(',', '.');
        }
        else if (s.Count(c => c == '.') > 1 ||
                 (s.Contains('.') && s.Length - s.LastIndexOf('.') - 1 == 3))
        {
            s = s.Replace(".", "");
        }

        return decimal.TryParse(
                   s,
                   NumberStyles.AllowDecimalPoint,
                   CultureInfo.InvariantCulture,
                   out value)
               && value >= 0;
    }

    static void FormazOsszevontTartomany(IXLRange tartomany)
    {
        tartomany.Style.Fill.BackgroundColor = XLColor.FromHtml("#D9EAD3");
        tartomany.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        tartomany.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        tartomany.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
    }

    static string Normalizal(string szoveg)
    {
        string normalized = szoveg.Normalize(NormalizationForm.FormD);
        var sb = new StringBuilder();

        foreach (char c in normalized)
        {
            if (CharUnicodeInfo.GetUnicodeCategory(c) ==
                UnicodeCategory.NonSpacingMark)
                continue;

            sb.Append(char.IsLetterOrDigit(c)
                ? char.ToLowerInvariant(c)
                : ' ');
        }

        return string.Join(" ",
            sb.ToString().Split(' ', StringSplitOptions.RemoveEmptyEntries));
    }

    // Pontos egyezés, ennek hiányában részleges egyezés
    static int KeresOszlop(Dictionary<string, int> columns, string nev)
    {
        string keresett = Normalizal(nev);

        if (columns.TryGetValue(keresett, out int index))
            return index;

        var talalat = columns.FirstOrDefault(c => c.Key.Contains(keresett));

        if (talalat.Key != null)
            return talalat.Value;

        throw new Exception($"Nem található a következő oszlop: {nev}");
    }

    static string GetCell(IXLRow row, int column)
    {
        return row.Cell(column).GetFormattedString().Trim();
    }

    static DateTime GetDate(IXLCell cell, int rowNumber)
    {
        if (cell.TryGetValue<DateTime>(out DateTime datum))
            return datum;

        string value = cell.GetFormattedString().Trim();

        string[] formats =
        {
            "yyyy. MM. dd. H:mm",
            "yyyy. MM. dd. HH:mm",
            "yyyy.MM.dd H:mm",
            "yyyy.MM.dd HH:mm",
            "yyyy. MM. dd.",
            "yyyy.MM.dd"
        };

        if (DateTime.TryParseExact(value, formats, Hu, DateTimeStyles.None, out datum))
            return datum;

        if (DateTime.TryParse(value, Hu, DateTimeStyles.None, out datum))
            return datum;

        throw new Exception($"Nem értelmezhető dátum a(z) {rowNumber}. sorban: \"{value}\"");
    }
}