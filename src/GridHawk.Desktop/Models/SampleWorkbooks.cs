// Sample workbooks shown in the GridHawk preview. Made-up people, businesses and numbers.
namespace GridHawk.Models;

public static class SampleWorkbooks
{
    private const string Green = "#17804A", Amber = "#B45309", Blue = "#2563EB", Purple = "#7C3AED";
    private const string GreenSoft = "#E3F4E9", AmberSoft = "#FDF1DC", BlueSoft = "#E3ECFD", PurpleSoft = "#EFE7FD";

    // ===== Household budget =====

    private static Sheet BudgetMonth()
    {
        var s = new Sheet { Name = "Monthly Budget", TabColor = Green, Description = "November's budget against what was actually spent.", Modified = DateTime.Today.AddHours(8).AddMinutes(40) };
        s.Width("A", 170).Width("B", 104).Width("C", 104).Width("D", 110).Width("E", 104);
        s.Put("A1", "Household Budget, November 2026").Bold("A1").Size("A1", 16).Color("A1", Green);
        s.Put("A2", "Planned spending against what we actually spent this month.").Italic("A2").Color("A2", "#6B7C72");
        s.Row("A3", "Category", "Budget", "Actual", "Difference", "% of budget").Header("A3:E3", Green);
        string[] categories = ["Rent", "Groceries", "Utilities", "Internet & phone", "Car payment", "Gas", "Insurance", "Dining out", "Entertainment", "Savings"];
        string[] budget = ["1450", "620", "210", "135", "389", "160", "178", "150", "90", "400"];
        string[] actual = ["1450", "588.42", "236.15", "135", "389", "142.8", "178", "212.6", "64.99", "400"];
        for (int i = 0; i < categories.Length; i++)
        {
            int r = i + 4;
            s.Row($"A{r}", categories[i], budget[i], actual[i], $"=B{r}-C{r}", $"=C{r}/B{r}");
        }
        s.Row("A14", "Total", "=SUM(B4:B13)", "=SUM(C4:C13)", "=B14-C14", "=C14/B14").Total("A14:E14").Fill("A14:E14", GreenSoft);
        s.Fmt("B4:D14", NumFmt.Currency).Fmt("E4:E14", NumFmt.Percent);
        s.Row("A16", "Take-home pay", "5200").Fmt("B16", NumFmt.Currency);
        s.Row("A17", "Left over", "=B16-C14").Fmt("B17", NumFmt.Currency).Bold("A17:B17").Color("B17", Green);
        s.Row("A18", "Categories over budget", "=COUNTIF(D4:D13,\"<0\")");
        s.Row("A19", "Biggest expense", "=MAX(C4:C13)").Fmt("B19", NumFmt.Currency);
        s.FrozenRows = 3;
        s.Active = CellRef.Parse("D14");
        s.Selection = new CellRange(s.Active);
        return s;
    }

    private static Sheet BudgetGoals()
    {
        var s = new Sheet { Name = "Savings Goals", TabColor = "#0EA5E9", Description = "What we're saving up for and how close we are.", Modified = DateTime.Today.AddDays(-2).AddHours(19) };
        s.Width("A", 160).Width("B", 100).Width("C", 100).Width("D", 96).Width("E", 120).Width("F", 104);
        s.Put("A1", "Savings Goals").Bold("A1").Size("A1", 16).Color("A1", Green);
        s.Row("A3", "Goal", "Target", "Saved", "Progress", "Still to save", "Status").Header("A3:F3", Green);
        (string Goal, string Target, string Saved)[] goals =
        [
            ("Emergency fund", "10000", "6850"),
            ("Summer vacation", "3500", "1240"),
            ("New laptop", "1800", "1800"),
            ("Holiday gifts", "900", "620"),
            ("Car repairs", "1200", "310"),
        ];
        for (int i = 0; i < goals.Length; i++)
        {
            int r = i + 4;
            s.Row($"A{r}", goals[i].Goal, goals[i].Target, goals[i].Saved, $"=C{r}/B{r}", $"=MAX(B{r}-C{r},0)",
                $"=IF(D{r}>=1,\"Done\",IF(D{r}>=0.5,\"On track\",\"Behind\"))");
        }
        s.Row("A9", "Total", "=SUM(B4:B8)", "=SUM(C4:C8)", "=C9/B9", "=SUM(E4:E8)", "=COUNTIF(F4:F8,\"Done\")&\" of \"&COUNTA(A4:A8)&\" done\"").Total("A9:F9").Fill("A9:F9", GreenSoft);
        s.Fmt("B4:C9", NumFmt.Currency).Fmt("D4:D9", NumFmt.Percent).Fmt("E4:E9", NumFmt.Currency).Align("F4:F9", HAlign.Center);
        s.Row("A11", "Monthly savings", "400").Fmt("B11", NumFmt.Currency);
        s.Row("A12", "Months to finish all goals", "=ROUNDUP(E9/B11,0)");
        return s;
    }

    private static Sheet BudgetYear()
    {
        var s = new Sheet { Name = "2026 So Far", TabColor = "#64748B", Description = "Income and spending for every month this year.", Modified = DateTime.Today.AddDays(-6).AddHours(20) };
        s.Width("A", 110).Width("B", 104).Width("C", 104).Width("D", 104).Width("E", 96);
        s.Row("A1", "Month", "Income", "Spending", "Saved", "Saved %").Header("A1:E1", "#475569");
        string[] months = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November"];
        string[] income = ["5200", "5200", "5450", "5200", "5200", "5200", "5600", "5200", "5200", "5200", "5200"];
        string[] spend = ["4310.55", "4120.4", "4655.1", "4402.75", "4588.2", "4710.9", "5240.35", "4498.6", "4377.15", "4502.8", "3797.56"];
        for (int i = 0; i < months.Length; i++)
        {
            int r = i + 2;
            s.Row($"A{r}", months[i], income[i], spend[i], $"=B{r}-C{r}", $"=D{r}/B{r}");
        }
        s.Row("A13", "Total", "=SUM(B2:B12)", "=SUM(C2:C12)", "=SUM(D2:D12)", "=D13/B13").Total("A13:E13");
        s.Row("A14", "Average", "=AVERAGE(B2:B12)", "=AVERAGE(C2:C12)", "=AVERAGE(D2:D12)").Italic("A14:D14");
        s.Row("A15", "Best month", null, null, "=MAX(D2:D12)").Italic("A15:D15");
        s.Fmt("B2:D15", NumFmt.Currency).Fmt("E2:E13", NumFmt.Percent1);
        s.FrozenRows = 1;
        return s;
    }

    public static readonly Workbook Budget = new()
    {
        FileName = "Household Budget 2026.xlsx",
        Title = "Household Budget 2026",
        Description = "Monthly budget against actual spending, savings goals and the year so far.",
        Color = Green,
        Folder = "Documents\\Finances",
        SizeKb = 46,
        Created = new DateTime(2026, 1, 2),
        Modified = DateTime.Today.AddHours(8).AddMinutes(40),
        LastOpened = DateTime.Today.AddHours(8).AddMinutes(40),
        Starred = true,
        Template = "Monthly budget",
        Author = "You",
        Sheets = [BudgetMonth(), BudgetGoals(), BudgetYear()],
        Charts =
        [
            new() { Title = "Budget vs. actual", Kind = ChartKind.Column, Sheet = "Monthly Budget", Categories = "A4:A13", Series = [("Budget", "B4:B13"), ("Actual", "C4:C13")], Format = NumFmt.Currency, Description = "Each category's budget next to what was spent." },
            new() { Title = "Where the money went", Kind = ChartKind.Doughnut, Sheet = "Monthly Budget", Categories = "A4:A13", Series = [("Actual", "C4:C13")], Format = NumFmt.Currency, Description = "November's spending by category." },
            new() { Title = "Income and spending in 2026", Kind = ChartKind.Line, Sheet = "2026 So Far", Categories = "A2:A12", Series = [("Income", "B2:B12"), ("Spending", "C2:C12")], Format = NumFmt.Currency, Description = "Month by month, January to November." },
            new() { Title = "Savings goals", Kind = ChartKind.Bar, Sheet = "Savings Goals", Categories = "A4:A8", Series = [("Target", "B4:B8"), ("Saved", "C4:C8")], Format = NumFmt.Currency, Description = "How much is saved toward each goal." },
        ],
    };

    // ===== Bookshop sales =====

    private static Sheet BooksQuarter()
    {
        var s = new Sheet { Name = "Q4 Sales", TabColor = Amber, Description = "Sales by category for October to December.", Modified = DateTime.Today.AddDays(-1).AddHours(17).AddMinutes(5) };
        s.Width("A", 170).Width("B", 100).Width("C", 100).Width("D", 100).Width("E", 110).Width("F", 84).Width("G", 104);
        s.Put("A1", "Maple Street Books: Q4 sales").Bold("A1").Size("A1", 16).Color("A1", Amber);
        s.Row("A2", "December is a forecast until the month closes.").Italic("A2").Color("A2", "#7C6F5E");
        s.Row("A3", "Category", "October", "November", "December", "Q4 total", "Share", "vs. Q3").Header("A3:G3", Amber);
        (string Name, string Oct, string Nov, string Dec, string Q3)[] rows =
        [
            ("Fiction", "8420", "9150", "12880", "27310"),
            ("Mystery & thriller", "4310", "4675", "6120", "13480"),
            ("Children's books", "3980", "4420", "7930", "11250"),
            ("Nonfiction", "5120", "5480", "7210", "16940"),
            ("Cookbooks", "1840", "2260", "3870", "5110"),
            ("Gifts & stationery", "1260", "1690", "4380", "3920"),
        ];
        for (int i = 0; i < rows.Length; i++)
        {
            int r = i + 4;
            s.Row($"A{r}", rows[i].Name, rows[i].Oct, rows[i].Nov, rows[i].Dec, $"=SUM(B{r}:D{r})", $"=E{r}/$E$10", $"=E{r}/{rows[i].Q3}-1");
        }
        s.Row("A10", "Total", "=SUM(B4:B9)", "=SUM(C4:C9)", "=SUM(D4:D9)", "=SUM(E4:E9)", "=SUM(F4:F9)", "=E10/78010-1").Total("A10:G10").Fill("A10:G10", AmberSoft);
        s.Fmt("B4:E10", NumFmt.Currency).Fmt("F4:F10", NumFmt.Percent).Fmt("G4:G10", NumFmt.Percent1);
        s.Row("A12", "Biggest month", "=MAX(B10:D10)").Fmt("B12", NumFmt.Currency);
        s.Row("A13", "Average month", "=AVERAGE(B10:D10)").Fmt("B13", NumFmt.Currency);
        s.Row("A14", "Categories up on Q3", "=COUNTIF(G4:G9,\">0\")&\" of 6\"");
        s.FrozenRows = 3;
        return s;
    }

    private static Sheet BooksTitles()
    {
        var s = new Sheet { Name = "Top Titles", TabColor = "#D97706", Description = "The ten best-selling titles this quarter.", Modified = DateTime.Today.AddDays(-1).AddHours(16) };
        s.Width("A", 56).Width("B", 230).Width("C", 150).Width("D", 120).Width("E", 72).Width("F", 84).Width("G", 104);
        s.Row("A1", "Rank", "Title", "Author", "Category", "Units", "Price", "Revenue").Header("A1:G1", Amber);
        (string Title, string Author, string Category, string Units, string Price)[] titles =
        [
            ("The Lantern Keeper's Daughter", "Rosalind Avery", "Fiction", "212", "27.99"),
            ("Murder at Harrow Lake", "Desmond Pike", "Mystery & thriller", "168", "18.99"),
            ("Small Kitchen, Big Flavor", "Priya Natarajan", "Cookbooks", "141", "34.5"),
            ("Otto and the Moon Balloon", "Clara Bell", "Children's books", "137", "16.99"),
            ("A River in Winter", "Tomas Lindqvist", "Fiction", "126", "26"),
            ("The Quiet Atlas", "June Okafor", "Nonfiction", "118", "29.99"),
            ("Ten Thousand Steps", "Marcus Hale", "Nonfiction", "97", "24.95"),
            ("Glass Orchard", "Rosalind Avery", "Fiction", "94", "17.99"),
            ("The Night Ferry", "Desmond Pike", "Mystery & thriller", "88", "18.99"),
            ("Puddle Jumpers", "Clara Bell", "Children's books", "83", "12.99"),
        ];
        for (int i = 0; i < titles.Length; i++)
        {
            int r = i + 2;
            s.Row($"A{r}", (i + 1).ToString(), titles[i].Title, titles[i].Author, titles[i].Category, titles[i].Units, titles[i].Price, $"=E{r}*F{r}");
        }
        s.Row("A12", null, "Top ten total", null, null, "=SUM(E2:E11)", "=G12/E12", "=SUM(G2:G11)").Total("A12:G12");
        s.Align("A2:A11", HAlign.Center).Fmt("F2:G12", NumFmt.Currency).Fmt("E2:E12", NumFmt.Integer);
        s.Row("B14", "Rosalind Avery titles", null, null, "=SUMIF(C2:C11,\"Rosalind Avery\",E2:E11)").Fmt("E14", NumFmt.Integer);
        s.Row("B15", "Fiction revenue", null, null, null, null, "=SUMIF(D2:D11,\"Fiction\",G2:G11)").Fmt("G15", NumFmt.Currency);
        s.FrozenRows = 1;
        return s;
    }

    public static readonly Workbook Bookshop = new()
    {
        FileName = "Maple Street Books Sales.xlsx",
        Title = "Maple Street Books Sales",
        Description = "Fourth-quarter sales by category and the best-selling titles for a small bookshop.",
        Color = "#D97706",
        Folder = "Documents\\Bookshop",
        SizeKb = 64,
        Created = new DateTime(2025, 1, 6),
        Modified = DateTime.Today.AddDays(-1).AddHours(17).AddMinutes(5),
        LastOpened = DateTime.Today.AddDays(-1).AddHours(17).AddMinutes(5),
        Shared = true,
        Template = "Sales report",
        Author = "Ellen Marsh",
        Sheets = [BooksQuarter(), BooksTitles()],
        Charts =
        [
            new() { Title = "Q4 sales by month", Kind = ChartKind.Column, Sheet = "Q4 Sales", Categories = "A4:A9", Series = [("October", "B4:B9"), ("November", "C4:C9"), ("December", "D4:D9")], Format = NumFmt.Currency, Description = "Each category, month by month." },
            new() { Title = "Share of Q4 sales", Kind = ChartKind.Pie, Sheet = "Q4 Sales", Categories = "A4:A9", Series = [("Q4 total", "E4:E9")], Format = NumFmt.Currency, Description = "How the quarter splits between categories." },
            new() { Title = "Top titles by revenue", Kind = ChartKind.Bar, Sheet = "Top Titles", Categories = "B2:B11", Series = [("Revenue", "G2:G11")], Format = NumFmt.Currency, Description = "The ten best sellers." },
        ],
    };

    // ===== Gradebook =====

    private static Sheet GradesClass()
    {
        var s = new Sheet { Name = "Gradebook", TabColor = Blue, Description = "Scores for every assignment, with averages and letter grades.", Modified = DateTime.Today.AddDays(-3).AddHours(21).AddMinutes(15) };
        s.Width("A", 150).Width("B", 72).Width("C", 72).Width("D", 80).Width("E", 76).Width("F", 72).Width("G", 84).Width("H", 64).Width("I", 72);
        s.Put("A1", "STAT 101: Introduction to Statistics, Fall 2026").Bold("A1").Size("A1", 15).Color("A1", Blue);
        s.Row("A3", "Student", "Quiz 1", "Quiz 2", "Midterm", "Project", "Final", "Average", "Grade", "Result").Header("A3:I3", Blue);
        (string Name, int[] Scores)[] students =
        [
            ("Avery, Jordan", new[] { 92, 88, 85, 95, 90 }),
            ("Bennett, Sky", new[] { 78, 82, 74, 88, 80 }),
            ("Castillo, Mara", new[] { 95, 97, 93, 98, 96 }),
            ("Dawson, Eli", new[] { 64, 70, 58, 75, 61 }),
            ("Fischer, Lena", new[] { 88, 85, 90, 84, 87 }),
            ("Greene, Omar", new[] { 72, 68, 77, 80, 74 }),
            ("Hughes, Talia", new[] { 55, 61, 52, 70, 57 }),
            ("Ibarra, Nico", new[] { 83, 90, 86, 92, 88 }),
            ("Jensen, Kai", new[] { 91, 79, 84, 89, 82 }),
            ("Kowalski, Rae", new[] { 69, 74, 71, 78, 66 }),
            ("Lin, Hana", new[] { 98, 94, 96, 97, 99 }),
            ("Moreau, Theo", new[] { 80, 77, 82, 85, 79 }),
        ];
        for (int i = 0; i < students.Length; i++)
        {
            int r = i + 4;
            var sc = students[i].Scores;
            s.Row($"A{r}", students[i].Name, sc[0].ToString(), sc[1].ToString(), sc[2].ToString(), sc[3].ToString(), sc[4].ToString(),
                $"=AVERAGE(B{r}:F{r})", $"=IF(G{r}>=90,\"A\",IF(G{r}>=80,\"B\",IF(G{r}>=70,\"C\",IF(G{r}>=60,\"D\",\"F\"))))", $"=IF(G{r}>=60,\"Pass\",\"Fail\")");
        }
        s.Row("A16", "Class average", "=AVERAGE(B4:B15)", "=AVERAGE(C4:C15)", "=AVERAGE(D4:D15)", "=AVERAGE(E4:E15)", "=AVERAGE(F4:F15)", "=AVERAGE(G4:G15)").Total("A16:I16").Fill("A16:I16", BlueSoft);
        s.Row("A17", "Highest", "=MAX(B4:B15)", "=MAX(C4:C15)", "=MAX(D4:D15)", "=MAX(E4:E15)", "=MAX(F4:F15)", "=MAX(G4:G15)");
        s.Row("A18", "Lowest", "=MIN(B4:B15)", "=MIN(C4:C15)", "=MIN(D4:D15)", "=MIN(E4:E15)", "=MIN(F4:F15)", "=MIN(G4:G15)");
        s.Row("A19", "Median", "=MEDIAN(B4:B15)", "=MEDIAN(C4:C15)", "=MEDIAN(D4:D15)", "=MEDIAN(E4:E15)", "=MEDIAN(F4:F15)", "=MEDIAN(G4:G15)");
        s.Fmt("G4:G19", NumFmt.Decimal1).Fmt("B16:F16", NumFmt.Decimal1).Fmt("B19:F19", NumFmt.Decimal1).Align("B4:I19", HAlign.Center).Bold("H4:H15");
        s.Row("A21", "Students passing", "=COUNTIF(I4:I15,\"Pass\")&\" of \"&COUNTA(A4:A15)");
        s.FrozenRows = 3;
        return s;
    }

    private static Sheet GradesSummary()
    {
        var s = new Sheet { Name = "Grade Summary", TabColor = "#60A5FA", Description = "How many students got each letter grade.", Modified = DateTime.Today.AddDays(-3).AddHours(21).AddMinutes(20) };
        s.Width("A", 90).Width("B", 96).Width("C", 96);
        s.Row("A1", "Grade", "Students", "Share").Header("A1:C1", Blue);
        string[] grades = ["A", "B", "C", "D", "F"];
        for (int i = 0; i < grades.Length; i++)
        {
            int r = i + 2;
            s.Row($"A{r}", grades[i], $"=COUNTIF(Gradebook!H4:H15,A{r})", $"=B{r}/$B$7");
        }
        s.Row("A7", "Total", "=SUM(B2:B6)", "=SUM(C2:C6)").Total("A7:C7");
        s.Fmt("C2:C7", NumFmt.Percent).Align("A2:B7", HAlign.Center);
        s.Row("A9", "Class average", "=Gradebook!G16").Fmt("B9", NumFmt.Decimal1);
        s.Row("A10", "Top student", "=IF(Gradebook!G14=Gradebook!G17,Gradebook!A14,\"See gradebook\")");
        return s;
    }

    public static readonly Workbook Gradebook = new()
    {
        FileName = "STAT 101 Gradebook.xlsx",
        Title = "STAT 101 Gradebook",
        Description = "Quiz, midterm, project and final scores for a college statistics class, with letter grades.",
        Color = Blue,
        Folder = "Documents\\Teaching",
        SizeKb = 38,
        Created = new DateTime(2026, 8, 24),
        Modified = DateTime.Today.AddDays(-3).AddHours(21).AddMinutes(20),
        LastOpened = DateTime.Today.AddDays(-3).AddHours(21).AddMinutes(20),
        Starred = true,
        Template = "Gradebook",
        Author = "Dr. Noor Haddad",
        Sheets = [GradesClass(), GradesSummary()],
        Charts =
        [
            new() { Title = "Class average by assignment", Kind = ChartKind.Column, Sheet = "Gradebook", Categories = "B3:F3", Series = [("Class average", "B16:F16"), ("Highest", "B17:F17")], Format = NumFmt.Decimal1, Description = "How the class did on each assignment." },
            new() { Title = "Letter grades", Kind = ChartKind.Pie, Sheet = "Grade Summary", Categories = "A2:A6", Series = [("Students", "B2:B6")], Description = "How many students have each grade." },
        ],
    };

    // ===== Fleet fuel log =====

    private static Sheet FuelLog()
    {
        var s = new Sheet { Name = "Fuel Log", TabColor = Purple, Description = "Every fill-up for the delivery vans and the pickup.", Modified = DateTime.Today.AddDays(-9).AddHours(15) };
        s.Width("A", 96).Width("B", 112).Width("C", 92).Width("D", 72).Width("E", 80).Width("F", 84).Width("G", 92).Width("H", 72);
        s.Row("A1", "Date", "Vehicle", "Odometer", "Miles", "Gallons", "Price/gal", "Cost", "MPG").Header("A1:H1", Purple);
        (string Date, string Vehicle, string Odometer, string Miles, string Gallons, string Price)[] log =
        [
            ("2026-10-01", "Van 1", "48210", "312", "21.4", "3.29"),
            ("2026-10-03", "Pickup", "61890", "268", "15.8", "3.31"),
            ("2026-10-06", "Van 2", "35402", "298", "20.1", "3.27"),
            ("2026-10-09", "Van 1", "48528", "318", "22", "3.35"),
            ("2026-10-13", "Van 2", "35711", "309", "21.2", "3.33"),
            ("2026-10-15", "Pickup", "62151", "261", "15.1", "3.38"),
            ("2026-10-18", "Van 1", "48841", "313", "21.6", "3.36"),
            ("2026-10-22", "Van 2", "36019", "308", "20.7", "3.31"),
            ("2026-10-26", "Pickup", "62420", "269", "16", "3.29"),
            ("2026-10-29", "Van 1", "49160", "319", "21.9", "3.24"),
            ("2026-11-02", "Van 2", "36322", "303", "20.5", "3.22"),
            ("2026-11-05", "Pickup", "62688", "268", "15.6", "3.19"),
            ("2026-11-09", "Van 1", "49471", "311", "21.3", "3.21"),
            ("2026-11-12", "Van 2", "36633", "311", "21", "3.18"),
        ];
        for (int i = 0; i < log.Length; i++)
        {
            int r = i + 2;
            var e = log[i];
            s.Row($"A{r}", e.Date, e.Vehicle, e.Odometer, e.Miles, e.Gallons, e.Price, $"=E{r}*F{r}", $"=D{r}/E{r}");
        }
        s.Row("A16", "Total", null, null, "=SUM(D2:D15)", "=SUM(E2:E15)", "=G16/E16", "=SUM(G2:G15)", "=D16/E16").Total("A16:H16").Fill("A16:H16", PurpleSoft);
        s.Fmt("A2:A15", NumFmt.Date).Fmt("C2:D16", NumFmt.Integer).Fmt("E2:E16", NumFmt.Decimal1).Fmt("F2:G16", NumFmt.Currency).Fmt("H2:H16", NumFmt.Decimal1);
        s.Row("A18", "Fill-ups", null, "=COUNT(D2:D15)");
        s.Row("A19", "Cost per mile", null, "=G16/D16").Fmt("C19", NumFmt.Currency);
        s.FrozenRows = 1;
        return s;
    }

    private static Sheet FuelByVehicle()
    {
        var s = new Sheet { Name = "By Vehicle", TabColor = "#A78BFA", Description = "Totals for each vehicle, worked out from the fuel log.", Modified = DateTime.Today.AddDays(-9).AddHours(15).AddMinutes(10) };
        s.Width("A", 100).Width("B", 80).Width("C", 84).Width("D", 84).Width("E", 96).Width("F", 72).Width("G", 104);
        s.Row("A1", "Vehicle", "Fill-ups", "Miles", "Gallons", "Fuel cost", "MPG", "Cost per mile").Header("A1:G1", Purple);
        string[] vehicles = ["Van 1", "Van 2", "Pickup"];
        for (int i = 0; i < vehicles.Length; i++)
        {
            int r = i + 2;
            s.Row($"A{r}", vehicles[i],
                $"=COUNTIF('Fuel Log'!B2:B15,A{r})",
                $"=SUMIF('Fuel Log'!B2:B15,A{r},'Fuel Log'!D2:D15)",
                $"=SUMIF('Fuel Log'!B2:B15,A{r},'Fuel Log'!E2:E15)",
                $"=SUMIF('Fuel Log'!B2:B15,A{r},'Fuel Log'!G2:G15)",
                $"=C{r}/D{r}",
                $"=E{r}/C{r}");
        }
        s.Row("A5", "All", "=SUM(B2:B4)", "=SUM(C2:C4)", "=SUM(D2:D4)", "=SUM(E2:E4)", "=C5/D5", "=E5/C5").Total("A5:G5");
        s.Fmt("C2:C5", NumFmt.Integer).Fmt("D2:D5", NumFmt.Decimal1).Fmt("E2:E5", NumFmt.Currency).Fmt("F2:F5", NumFmt.Decimal1).Fmt("G2:G5", NumFmt.Currency);
        s.Row("A7", "Matches log", "=IF(ROUND(E5,2)=ROUND('Fuel Log'!G16,2),\"Yes\",\"No\")");
        return s;
    }

    public static readonly Workbook Fleet = new()
    {
        FileName = "Fleet Fuel Log.xlsx",
        Title = "Fleet Fuel Log",
        Description = "Fill-ups, miles per gallon and fuel costs for two delivery vans and a pickup.",
        Color = Purple,
        Folder = "Documents\\Fleet",
        SizeKb = 29,
        Created = new DateTime(2026, 9, 30),
        Modified = DateTime.Today.AddDays(-9).AddHours(15).AddMinutes(10),
        LastOpened = DateTime.Today.AddDays(-9).AddHours(15).AddMinutes(10),
        Shared = true,
        Template = "Mileage log",
        Author = "Sam Ortega",
        Sheets = [FuelLog(), FuelByVehicle()],
        Charts =
        [
            new() { Title = "Miles per gallon by vehicle", Kind = ChartKind.Bar, Sheet = "By Vehicle", Categories = "A2:A4", Series = [("MPG", "F2:F4")], Format = NumFmt.Decimal1, Description = "Average fuel economy since October 1." },
            new() { Title = "Cost of each fill-up", Kind = ChartKind.Line, Sheet = "Fuel Log", Categories = "A2:A15", Series = [("Cost", "G2:G15")], Format = NumFmt.Currency, Description = "Every fill-up in date order." },
        ],
    };

    public static readonly Workbook[] All = [Budget, Bookshop, Gradebook, Fleet];

    /// <summary>Most recently opened first.</summary>
    public static IEnumerable<Workbook> Recent => All.OrderByDescending(w => w.LastOpened);

    public static IEnumerable<ChartDef> AllCharts => All.SelectMany(w => w.Charts);
}
