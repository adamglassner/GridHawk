using System.IO;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using GridHawk.Models;
using GridHawk.Views;

namespace GridHawk.Services;

/// <summary>
/// <c>GridHawk.exe --screenshots &lt;folder&gt;</c>: captures every page in light and dark mode as PNGs, then exits.
/// Used by CI to publish screenshots.
/// </summary>
public static class Screenshots
{
    public static string? OutputFolder { get; set; }
    public static bool IsRunning => OutputFolder != null;

    private const double Width = 1440, Height = 920, Scale = 1.25;
    private static int _failures;

    public static async Task<int> RunAsync(MainWindow window)
    {
        Directory.CreateDirectory(OutputFolder!);
        window.WindowState = WindowState.Normal;
        window.Left = 0; window.Top = 0;
        window.Width = Width; window.Height = Height;
        await SelfTest.Idle();

        int n = 1;
        foreach (var mode in new[] { AppTheme.Light, AppTheme.Dark })
        {
            App.ApplyTheme(mode);
            string m = mode.ToLowerInvariant();
            foreach (var module in ModuleCatalog.All)
            {
                window.GoTo(module.Key, force: true);
                await Capture(window, $"{n++:00}-{module.Key}-{m}");
            }

            var budget = SampleWorkbooks.Budget.Sheet("Monthly Budget")!;
            window.OpenSheet(budget, CellRange.Parse("B4:C13"));
            await Capture(window, $"{n++:00}-sheet-budget-sum-{m}");

            window.OpenSheet(SampleWorkbooks.Gradebook.First, CellRange.Parse("H4"));
            if (window.CurrentPage is SheetView g) g.SetShowFormulas(true);
            await Capture(window, $"{n++:00}-sheet-gradebook-formulas-{m}");
            if (window.CurrentPage is SheetView g2) g2.SetShowFormulas(false);

            window.OpenSheet(SampleWorkbooks.Fleet.Sheet("By Vehicle")!, CellRange.Parse("F2"));
            if (window.CurrentPage is SheetView f) f.SetZoom(1.5);
            await Capture(window, $"{n++:00}-sheet-fleet-zoom-{m}");
            if (window.CurrentPage is SheetView f2) f2.SetZoom(1);

            window.OpenSheet(SampleWorkbooks.Bookshop.First, CellRange.Parse("B4:D9"));
            await Capture(window, $"{n++:00}-sheet-bookshop-{m}");

            foreach (var wb in SampleWorkbooks.All)
            {
                window.OpenCharts(wb);
                await Capture(window, $"{n++:00}-charts-{wb.Title.ToLowerInvariant().Replace(' ', '-')}-{m}");
            }
        }
        return _failures;
    }

    private static async Task Capture(Window window, string name)
    {
        try
        {
            await SelfTest.Idle();
            await Task.Delay(150);
            await SelfTest.Idle();
            var root = (FrameworkElement)window.Content;
            var bmp = new RenderTargetBitmap((int)(root.ActualWidth * Scale), (int)(root.ActualHeight * Scale), 96 * Scale, 96 * Scale, PixelFormats.Pbgra32);
            bmp.Render(root);
            var png = new PngBitmapEncoder();
            png.Frames.Add(BitmapFrame.Create(bmp));
            using var file = File.Create(Path.Combine(OutputFolder!, name + ".png"));
            png.Save(file);
        }
        catch (Exception ex)
        {
            _failures++;
            File.WriteAllText(Path.Combine(OutputFolder!, name + ".error.txt"), ex.ToString());
        }
    }
}
