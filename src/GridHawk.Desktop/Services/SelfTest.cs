using System.IO;
using System.Windows;
using System.Windows.Threading;
using GridHawk.Models;
using GridHawk.Views;

namespace GridHawk.Services;

/// <summary>
/// <c>GridHawk.exe --self-test &lt;file&gt;</c>: checks the formula engine and the sample workbooks (no errors, the
/// totals add up), then opens every page in light and dark mode, every sheet, moves around with the keyboard, selects
/// ranges, rows and columns, uses the Name Box, zooms, shows formulas, draws every chart and opens "Show data".
/// Writes PASS/FAIL lines to the file and exits with the number of failures. Used by CI.
/// </summary>
public static class SelfTest
{
    public static string? OutputFile { get; set; }
    public static bool IsRunning => OutputFile != null;

    private static readonly List<string> Lines = [];
    private static int _failures;

    public static void RecordUnhandled(Exception ex) => Fail("unhandled", ex);

    private static void Pass(string what) => Lines.Add($"PASS  {what}");

    private static void Fail(string what, Exception ex)
    {
        _failures++;
        Lines.Add($"FAIL  {what}: {ex.GetType().Name}: {ex.Message}");
    }

    private static async Task Check(string what, Func<Task> action)
    {
        try { await action(); Pass(what); }
        catch (Exception ex) { Fail(what, ex); }
    }

    private static Task Check(string what, Action action) => Check(what, () => { action(); return Task.CompletedTask; });

    private static void Expect(bool condition, string message)
    {
        if (!condition) throw new InvalidOperationException(message);
    }

    private static void Near(object? value, double expected, string what)
    {
        Expect(value is double d && Math.Abs(d - expected) < 0.005, $"{what} is {Values.AsText(value)}, expected {expected}");
    }

    private static void Same(object? value, string expected, string what)
    {
        Expect(value is string s && s == expected, $"{what} is \"{Values.AsText(value)}\", expected \"{expected}\"");
    }

    public static Task Idle() => Application.Current.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ApplicationIdle).Task;

    private static async Task<SheetView> Open(MainWindow window, Sheet sheet, CellRange? select = null)
    {
        window.OpenSheet(sheet, select);
        await Idle();
        var view = window.CurrentPage as SheetView ?? throw new InvalidOperationException("Sheets page not shown");
        Expect(view.Sheet == sheet, $"opened {sheet.Name} but the page shows {view.Sheet.Name}");
        return view;
    }

    /// <summary>Works out one formula in a scratch sheet that has 1, 2, 3 in A1:A3 and "x" in B1.</summary>
    private static object? Eval(string formula)
    {
        var sheet = new Sheet { Name = "Test" };
        sheet.Row("A1", "1").Put("A2", "2").Put("A3", "3").Put("B1", "x").Put("C1", formula);
        var book = new Workbook { FileName = "test.xlsx", Title = "Test", Sheets = [sheet] };
        return book.Sheets[0].Value("C1");
    }

    public static async Task<int> RunAsync(MainWindow window)
    {
        Lines.Add($"GridHawk {App.VersionText} self-test, {DateTime.Now:yyyy-MM-dd h:mm tt}");

        await Check("cell references and ranges", () =>
        {
            Expect(CellRef.ColName(0) == "A" && CellRef.ColName(25) == "Z" && CellRef.ColName(26) == "AA" && CellRef.ColName(701) == "ZZ" && CellRef.ColName(702) == "AAA", "column names");
            Expect(CellRef.Parse("$C$7") == new CellRef(6, 2) && CellRef.Parse("aa10") == new CellRef(9, 26), "parsing references");
            Expect(!CellRef.TryParse("7C", out _) && !CellRef.TryParse("A0", out _) && !CellRef.TryParse("", out _), "bad references are rejected");
            var r = CellRange.Parse("D5:B2");
            Expect(r.Address == "B2:D5" && r.Count == 12 && r.Contains(CellRef.Parse("C3")) && !r.Contains(CellRef.Parse("E3")), "ranges");
        });

        await Check("formula engine", () =>
        {
            Near(Eval("=1+2*3"), 7, "=1+2*3");
            Near(Eval("=(1+2)*3"), 9, "=(1+2)*3");
            Near(Eval("=2^3-1"), 7, "=2^3-1");
            Near(Eval("=-A2+10"), 8, "=-A2+10");
            Near(Eval("=50%"), 0.5, "=50%");
            Near(Eval("=SUM(A1:A3)"), 6, "=SUM(A1:A3)");
            Near(Eval("=SUM(A1:B1,10)"), 11, "=SUM(A1:B1,10) (text skipped)");
            Near(Eval("=AVERAGE(A1:A3)"), 2, "=AVERAGE");
            Near(Eval("=MIN(A1:A3)*MAX(A1:A3)"), 3, "=MIN*MAX");
            Near(Eval("=MEDIAN(5,1,3,2)"), 2.5, "=MEDIAN");
            Near(Eval("=COUNT(A1:B1)"), 1, "=COUNT");
            Near(Eval("=COUNTA(A1:B3)"), 4, "=COUNTA");
            Near(Eval("=COUNTIF(A1:A3,\">1\")"), 2, "=COUNTIF >1");
            Near(Eval("=SUMIF(A1:A3,\"<>2\")"), 4, "=SUMIF <>2");
            Near(Eval("=ROUND(2.345,2)"), 2.35, "=ROUND");
            Near(Eval("=ROUNDUP(2.01,0)+ROUNDDOWN(2.99,0)"), 5, "=ROUNDUP+ROUNDDOWN");
            Near(Eval("=MOD(-7,3)"), 2, "=MOD");
            Near(Eval("=$A$3*A2"), 6, "=$A$3*A2");
            Same(Eval("=IF(A1>A2,\"big\",\"small\")"), "small", "=IF");
            Same(Eval("=\"a\"&B1&A3"), "ax3", "=&");
            Same(Eval("=LEFT(\"Hello\",2)&UPPER(\"x\")"), "HeX", "=LEFT&UPPER");
            Same(Eval("=CONCAT(\"Q\",A3)"), "Q3", "=CONCAT");
            Expect(Eval("=A1<>A2") is true && Eval("=AND(A1=1,A2>1)") is true && Eval("=NOT(TRUE)") is false, "comparisons and logic");
            Expect(Eval("=A1/0") is CalcError { Code: "#DIV/0!" }, "dividing by zero gives #DIV/0!");
            Expect(Eval("=FOO(1)") is CalcError { Code: "#NAME?" }, "unknown functions give #NAME?");
            Expect(Eval("=B1*2") is CalcError { Code: "#VALUE!" }, "text times a number gives #VALUE!");
            Expect(Eval("=C1+1") is CalcError { Code: "#CYCLE!" }, "a formula that uses its own cell is caught");
            Same(Eval("=IFERROR(1/0,\"none\")"), "none", "=IFERROR");
            Expect(Values.Show(1234.5, NumFmt.Currency) == "$1,234.50" && Values.Show(-3.2, NumFmt.Currency) == "-$3.20", "currency format");
            Expect(Values.Show(0.256, NumFmt.Percent) == "26%" && Values.Show(1234.56, NumFmt.Integer) == "1,235", "percent and number formats");
            Expect(Values.Show(46000.0, NumFmt.Date) == DateTime.FromOADate(46000).ToString("M/d/yyyy", System.Globalization.CultureInfo.GetCultureInfo("en-US")), "date format");
            Expect(Values.General(1.0 / 3) == "0.3333333333" && Values.General(42) == "42", "General format");
        });

        await Check("sample workbooks have no errors", () =>
        {
            foreach (var w in SampleWorkbooks.All)
            {
                Expect(w.Sheets.Length > 0, $"{w.FileName} has no sheets");
                Expect(w.Sheets.Select(s => s.Name).Distinct(StringComparer.OrdinalIgnoreCase).Count() == w.Sheets.Length, $"{w.Title} has two sheets with the same name");
                foreach (var s in w.Sheets)
                {
                    Expect(s.Workbook == w, $"{s.Name} isn't linked to {w.Title}");
                    foreach (var (at, cell) in s.Cells)
                        if (cell.IsFormula && s.Value(at) is CalcError e)
                            throw new InvalidOperationException($"{w.Title} › {s.Name}!{at}: {cell.Input} gives {e.Code} ({e.Reason})");
                }
                foreach (var c in w.Charts)
                {
                    Expect(c.Workbook == w, $"chart {c.Title} isn't linked");
                    var labels = c.CategoryLabels();
                    Expect(labels.Length > 0, $"{c.Title} has no categories");
                    for (int i = 0; i < c.Series.Length; i++)
                    {
                        var values = c.SeriesValues(i);
                        Expect(values.Length == labels.Length, $"{c.Title}: series {c.Series[i].Name} has {values.Length} values for {labels.Length} categories");
                        Expect(values.Any(v => v != 0), $"{c.Title}: series {c.Series[i].Name} is all zero (wrong range?)");
                    }
                }
            }
        });

        await Check("sample totals add up", () =>
        {
            var month = SampleWorkbooks.Budget.Sheet("Monthly Budget")!;
            Near(month.Value("B14"), 3782, "budget total");
            Near(month.Value("C14"), 3796.96, "actual total");
            Near(month.Value("B17"), 1403.04, "left over");
            Near(month.Value("B18"), 2, "categories over budget");
            Expect(month.Display("D14") == "-$14.96" && month.Display("E14") == "100%", $"budget displays: {month.Display("D14")}, {month.Display("E14")}");
            var goals = SampleWorkbooks.Budget.Sheet("Savings Goals")!;
            Near(goals.Value("E9"), 6580, "still to save");
            Near(goals.Value("B12"), 17, "months to finish");
            Same(goals.Value("F9"), "1 of 5 done", "goals done");
            Same(goals.Value("F5"), "Behind", "vacation status");

            var q4 = SampleWorkbooks.Bookshop.Sheet("Q4 Sales")!;
            Near(q4.Value("E10"), 94995, "Q4 total");
            Near(q4.Value("F10"), 1, "shares add to 100%");
            Expect(q4.Value("G10") is double g && Math.Abs(g - 0.2177) < 0.0005, "Q4 vs Q3");
            var titles = SampleWorkbooks.Bookshop.Sheet("Top Titles")!;
            Near(titles.Value("E12"), 1264, "units");
            Near(titles.Value("G12"), 29991.65, "revenue");
            Near(titles.Value("E14"), 306, "SUMIF by author");

            var grades = SampleWorkbooks.Gradebook.Sheet("Gradebook")!;
            Near(grades.Value("G16"), 81.1333, "class average");
            Same(grades.Value("H5"), "B", "Bennett's grade");
            Same(grades.Value("I10"), "Fail", "Hughes's result");
            Same(grades.Value("B21"), "11 of 12", "students passing");
            var summary = SampleWorkbooks.Gradebook.Sheet("Grade Summary")!;
            Near(summary.Value("B2"), 3, "A grades");
            Near(summary.Value("B3"), 5, "B grades");
            Near(summary.Value("B7"), 12, "students counted");
            Same(summary.Value("B10"), "Lin, Hana", "top student");

            var log = SampleWorkbooks.Fleet.Sheet("Fuel Log")!;
            Near(log.Value("D16"), 4168, "miles");
            Near(log.Value("G16"), 899.381, "fuel cost");
            Expect(log.Display("A2") == "10/1/2026", $"date shows as {log.Display("A2")}");
            var byVehicle = SampleWorkbooks.Fleet.Sheet("By Vehicle")!;
            Near(byVehicle.Value("B2"), 5, "Van 1 fill-ups");
            Near(byVehicle.Value("C4"), 1066, "pickup miles");
            Same(byVehicle.Value("B7"), "Yes", "by-vehicle totals match the log");
        });

        foreach (var mode in new[] { AppTheme.Light, AppTheme.Dark })
        {
            App.ApplyTheme(mode);
            foreach (var module in ModuleCatalog.All)
            {
                await Check($"{mode}: {module.Title}", async () =>
                {
                    window.GoTo(module.Key, force: true);
                    await Idle();
                    Expect(window.CurrentPage != null, "no page shown");
                });
            }

            foreach (var wb in SampleWorkbooks.All)
            {
                foreach (var sheet in wb.Sheets)
                {
                    await Check($"{mode}: {wb.Title} › {sheet.Name}", async () =>
                    {
                        var view = await Open(window, sheet, new CellRange(new CellRef(0, 0)));
                        Expect(view.SheetTabCount == wb.Sheets.Length, $"{view.SheetTabCount} tabs for {wb.Sheets.Length} sheets");
                        Expect(view.NameBoxText == "A1", $"Name Box shows {view.NameBoxText}");

                        // Keyboard-style moves
                        view.Move(1, 0); view.Move(0, 1);
                        Expect(view.Active == new CellRef(1, 1) && view.NameBoxText == "B2", $"moved to {view.NameBoxText}");
                        view.Move(-5, -5);
                        Expect(view.Active == new CellRef(0, 0), "moving past A1 should stop at A1");
                        view.Move(2, 2, extend: true);
                        Expect(view.Selection.Address == "A1:C3" && view.Active == new CellRef(0, 0), $"Shift+arrows selected {view.Selection.Address}");

                        // Every filled cell shows its formula or value in the formula bar
                        foreach (var (at, cell) in sheet.Cells.Where(kv => !kv.Value.IsEmpty).Take(40))
                        {
                            view.Select(at);
                            Expect(view.FormulaText == cell.Input || (cell.Format == NumFmt.Date && view.FormulaText == sheet.Display(at)), $"{at}: formula bar shows \"{view.FormulaText}\"");
                        }

                        // The used range: Sum/Count in the status bar
                        var used = sheet.UsedRange;
                        view.SelectRange(used);
                        await Idle();
                        Expect(view.NameBoxText == used.Address, $"Name Box shows {view.NameBoxText} for {used.Address}");
                        Expect(view.StatusText.Contains("Count:"), $"status bar shows \"{view.StatusText}\"");
                        Expect(view.GoToAddress("C5") && view.Active == new CellRef(4, 2), "Name Box: C5");
                        Expect(view.GoToAddress("b2:d4") && view.Selection.Address == "B2:D4", "Name Box: b2:d4");
                        Expect(!view.GoToAddress("hello there"), "Name Box accepted nonsense");
                        view.SelectColumn(1);
                        Expect(view.Selection.Left == 1 && view.Selection.Right == 1 && view.Selection.Top == 0, "column select");
                        view.SelectRow(3, extend: false);
                        view.SelectRow(5, extend: true);
                        Expect(view.Selection.Top == 3 && view.Selection.Bottom == 5 && view.Selection.Left == 0, $"row select gave {view.Selection.Address}");
                        view.SelectAll();
                        Expect(view.Selection.Top == 0 && view.Selection.Left == 0 && view.Selection.Count > 1000, "select all");

                        // View options
                        view.SetShowFormulas(true);
                        await Idle();
                        Expect(view.ShowFormulas, "formulas didn't show");
                        view.SetShowFormulas(false);
                        view.SetGridlines(false);
                        await Idle();
                        view.SetGridlines(true);
                        foreach (var z in SheetView.ZoomSteps)
                        {
                            view.SetZoom(z);
                            await Idle();
                            Expect(Math.Abs(view.Zoom - z) < 0.001, $"zoom {z}");
                        }
                        view.SetZoom(1);
                        view.ZoomStep(1);
                        Expect(view.Zoom > 1, "zoom in");
                        view.ZoomStep(-1);
                        Expect(Math.Abs(view.Zoom - 1) < 0.001, "zoom back to 100%");
                    });
                }

                await Check($"{mode}: sheet tabs in {wb.Title}", async () =>
                {
                    var view = await Open(window, wb.First);
                    view.Select(CellRef.Parse("B3"));
                    for (int i = 1; i < wb.Sheets.Length; i++)
                    {
                        view.NextSheet(1);
                        await Idle();
                        Expect(view.Sheet == wb.Sheets[i], $"next sheet shows {view.Sheet.Name}");
                    }
                    view.NextSheet(1);
                    Expect(view.Sheet == wb.Sheets[^1], "next sheet past the last one");
                    view.SelectSheet(wb.First);
                    Expect(view.Active == CellRef.Parse("B3"), $"coming back to the first sheet selected {view.Active} (should remember B3)");
                    if (wb.Sheets.Length > 1)
                    {
                        Expect(view.GoToAddress($"'{wb.Sheets[1].Name}'!A2") && view.Sheet == wb.Sheets[1], "Name Box: another sheet");
                    }
                    window.GoTo("home", force: true);
                    await Idle();
                    window.OpenWorkbook(wb);
                    await Idle();
                    var again = window.CurrentPage as SheetView ?? throw new InvalidOperationException("Sheets page not shown");
                    Expect(again.Sheet == (wb.Sheets.Length > 1 ? wb.Sheets[1] : wb.First), "reopening a workbook should return to the sheet you were on");
                });

                await Check($"{mode}: charts in {wb.Title}", async () =>
                {
                    window.OpenCharts(wb);
                    await Idle();
                    var view = window.CurrentPage as ChartsView ?? throw new InvalidOperationException("Charts page not shown");
                    Expect(view.Workbook == wb && view.ChartCount == wb.Charts.Length && view.Drawn.Count == wb.Charts.Length, $"{view.ChartCount} charts for {wb.Charts.Length}");
                    foreach (var control in view.Drawn)
                    {
                        Expect(control.ActualWidth > 100 && control.ActualHeight > 100, $"{control.Chart.Title} wasn't laid out");
                        Expect(control.Legend.Any(), $"{control.Chart.Title} has no legend");
                        int hits = 0;
                        for (double x = 0; x < control.ActualWidth; x += 12)
                            for (double y = 0; y < control.ActualHeight; y += 12)
                                if (control.IndexAt(new Point(x, y)) >= 0) hits++;
                        Expect(hits > 0, $"{control.Chart.Title}: hovering finds nothing");
                        Expect(control.Describe(0).StartsWith(control.Labels[0], StringComparison.Ordinal), $"{control.Chart.Title}: tooltip");
                    }
                    var chart = wb.Charts[0];
                    window.OpenSheet(chart.SourceSheet, chart.DataRange);
                    await Idle();
                    var sheet = window.CurrentPage as SheetView ?? throw new InvalidOperationException("Show data didn't open the sheet");
                    Expect(sheet.Sheet == chart.SourceSheet && sheet.Selection == chart.DataRange, $"Show data selected {sheet.Selection.Address} on {sheet.Sheet.Name}");
                });
            }

            await Check($"{mode}: chart page workbook switch", async () =>
            {
                window.OpenCharts(SampleWorkbooks.Budget);
                await Idle();
                var view = window.CurrentPage as ChartsView ?? throw new InvalidOperationException("Charts page not shown");
                view.SetWorkbook(SampleWorkbooks.Fleet);
                await Idle();
                Expect(view.ChartCount == SampleWorkbooks.Fleet.Charts.Length && window.CurrentWorkbook == SampleWorkbooks.Fleet, "switching workbook on the Charts page");
            });

            await Check($"{mode}: Workbooks filters", async () =>
            {
                window.GoTo("workbooks", force: true);
                await Idle();
                var view = window.CurrentPage as WorkbooksView ?? throw new InvalidOperationException("Workbooks page not shown");
                foreach (var f in Enum.GetValues<WorkbookFilter>())
                {
                    view.SetFilter(f);
                    int expected = SampleWorkbooks.All.Count(w => WorkbooksView.Matches(w, f));
                    Expect(view.RowCount == expected, $"filter {WorkbooksView.Label(f)}: {view.RowCount} rows, expected {expected}");
                }
                view.SetFilter(WorkbookFilter.All);
                Expect(view.RowCount == SampleWorkbooks.All.Length, "All workbooks doesn't list every workbook");
            });

            await Check($"{mode}: toast", async () => { Toaster.Soon("Self-test"); await Idle(); });
        }
        Lines.Add(_failures == 0 ? "ALL PASSED" : $"{_failures} FAILED");
        try { File.WriteAllLines(OutputFile!, Lines); } catch { /* nothing else we can do */ }
        return _failures;
    }
}
