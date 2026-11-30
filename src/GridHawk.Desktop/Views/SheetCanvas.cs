using System.Globalization;
using System.Windows;
using System.Windows.Media;
using GridHawk.Models;

namespace GridHawk.Views;

/// <summary>
/// Draws a sheet's cells: gridlines, fills, totals lines and text (numbers right, text left, text spilling into empty
/// cells to its right and #### when a number doesn't fit, like Excel). Drawn directly rather than with thousands of
/// controls, so it stays fast and sharp at every zoom. The selection is drawn on top by <see cref="SelectionLayer"/>.
/// </summary>
public sealed class SheetCanvas : FrameworkElement
{
    public const double Pad = 6, BaseFont = 14; // 10.5 pt

    public Sheet Sheet { get; private set; }
    public double Zoom { get; private set; } = 1;
    public bool ShowGridlines { get; private set; } = true;
    public bool ShowFormulas { get; private set; }
    public int Rows { get; private set; }
    public int Cols { get; private set; }

    private double[] _x = [0];
    private double[] _y = [0];

    public SheetCanvas(Sheet sheet)
    {
        Sheet = sheet;
        SnapsToDevicePixels = true;
        Layout();
        Loaded += (_, _) => App.ThemeChanged += OnTheme;
        Unloaded += (_, _) => App.ThemeChanged -= OnTheme;
    }

    private void OnTheme(object? sender, EventArgs e) => InvalidateVisual();

    public void SetSheet(Sheet sheet) { Sheet = sheet; Layout(); }
    public void SetZoom(double zoom) { Zoom = zoom; Layout(); }
    public void SetGridlines(bool show) { ShowGridlines = show; InvalidateVisual(); }
    public void SetShowFormulas(bool show) { ShowFormulas = show; InvalidateVisual(); }

    /// <summary>Works out where every row and column starts at the current zoom.</summary>
    private void Layout()
    {
        Rows = Sheet.RowCount;
        Cols = Sheet.ColCount;
        _x = new double[Cols + 1];
        for (int c = 0; c < Cols; c++) _x[c + 1] = _x[c] + Math.Round(Sheet.Width(c) * Zoom);
        _y = new double[Rows + 1];
        for (int r = 0; r < Rows; r++) _y[r + 1] = _y[r] + Math.Round(Sheet.Height(r) * Zoom);
        InvalidateMeasure();
        InvalidateVisual();
    }

    public double ColX(int c) => _x[Math.Clamp(c, 0, Cols)];
    public double ColW(int c) => _x[c + 1] - _x[c];
    public double RowY(int r) => _y[Math.Clamp(r, 0, Rows)];
    public double RowH(int r) => _y[r + 1] - _y[r];
    public double TotalWidth => _x[Cols];
    public double TotalHeight => _y[Rows];

    public Rect CellRect(CellRef c) => new(ColX(c.Col), RowY(c.Row), ColW(c.Col), RowH(c.Row));

    public Rect RangeRect(CellRange r) => new(ColX(r.Left), RowY(r.Top), ColX(r.Right + 1) - ColX(r.Left), RowY(r.Bottom + 1) - RowY(r.Top));

    /// <summary>The cell under a point (clamped to the grid).</summary>
    public CellRef HitTest(Point p) => new(Find(_y, p.Y, Rows), Find(_x, p.X, Cols));

    private static int Find(double[] edges, double v, int count)
    {
        if (v <= 0) return 0;
        int lo = 0, hi = count - 1;
        while (lo < hi)
        {
            int mid = (lo + hi + 1) / 2;
            if (edges[mid] <= v) lo = mid; else hi = mid - 1;
        }
        return lo;
    }

    protected override Size MeasureOverride(Size availableSize) => new(TotalWidth, TotalHeight);

    public static Brush Res(string key) => Application.Current.TryFindResource(key) as Brush ?? Brushes.Transparent;

    public double FontPx(Cell? cell) => (cell is { Size: > 0 } ? cell.Size * 4 / 3 : BaseFont) * Zoom;

    /// <summary>What a cell shows: its value (or its formula when formulas are showing).</summary>
    public string TextOf(CellRef at, Cell cell) => ShowFormulas && cell.IsFormula ? cell.Input : Sheet.Display(at);

    protected override void OnRender(DrawingContext dc)
    {
        bool dark = App.IsDark;
        double dpi = VisualTreeHelper.GetDpi(this).PixelsPerDip;
        var surface = Res("Brush.Surface");
        var grid = Res("Brush.GridLine");
        var text = Res("Brush.Text");
        var muted = Res("Brush.TextMuted");
        dc.DrawRectangle(surface, null, new Rect(0, 0, TotalWidth, TotalHeight));

        if (ShowGridlines)
        {
            for (int c = 1; c <= Cols; c++) dc.DrawRectangle(grid, null, new Rect(_x[c] - 1, 0, 1, TotalHeight));
            for (int r = 1; r <= Rows; r++) dc.DrawRectangle(grid, null, new Rect(0, _y[r] - 1, TotalWidth, 1));
        }

        var cells = Sheet.Cells.Where(kv => kv.Key.Row < Rows && kv.Key.Col < Cols).ToList();

        // Fills (they hide the gridlines, like Excel)
        foreach (var (at, cell) in cells)
        {
            if (cell.Fill == null) continue;
            var r = CellRect(at);
            dc.DrawRectangle(Tone.Brush(cell.Fill, dark, fill: true), null, r);
        }
        if (ShowGridlines)
        {
            // Keep a faint line between filled cells so header rows still read as cells.
            var faint = new SolidColorBrush(Color.FromArgb(dark ? (byte)40 : (byte)46, 255, 255, 255));
            faint.Freeze();
            foreach (var (at, cell) in cells)
            {
                if (cell.Fill == null) continue;
                var r = CellRect(at);
                dc.DrawRectangle(faint, null, new Rect(r.Right - 1, r.Y, 1, r.Height));
            }
        }

        // Totals lines
        foreach (var (at, cell) in cells)
            if (cell.TopBorder)
            {
                var r = CellRect(at);
                dc.DrawRectangle(muted, null, new Rect(r.X, r.Y - 1, r.Width, Math.Max(1.5, 1.5 * Zoom)));
            }

        // Frozen rows (a darker line under them)
        if (Sheet.FrozenRows > 0 && Sheet.FrozenRows < Rows)
            dc.DrawRectangle(Res("Brush.BarMuted"), null, new Rect(0, _y[Sheet.FrozenRows] - 1, TotalWidth, 1.5));

        // Text
        foreach (var (at, cell) in cells)
        {
            if (cell.IsEmpty) continue;
            object? value = Sheet.Value(at);
            string shown = TextOf(at, cell);
            if (shown.Length == 0) continue;
            bool isNumber = value is double && !(ShowFormulas && cell.IsFormula);
            var align = cell.Align != HAlign.Auto ? cell.Align
                : ShowFormulas && cell.IsFormula ? HAlign.Left
                : value switch { double => HAlign.Right, bool or CalcError => HAlign.Center, _ => HAlign.Left };
            Brush brush = cell.Color != null ? Tone.Brush(cell.Color, dark, fill: false, onFill: cell.Fill != null)
                : value is CalcError ? Res("Brush.Danger") : text;
            var face = new Typeface(new FontFamily("Segoe UI"), cell.Italic ? FontStyles.Italic : FontStyles.Normal,
                cell.Bold ? FontWeights.SemiBold : FontWeights.Normal, FontStretches.Normal);
            var ft = new FormattedText(shown, CultureInfo.CurrentUICulture, FlowDirection.LeftToRight, face, FontPx(cell), brush, dpi);

            var rect = CellRect(at);
            double pad = Pad * Zoom;
            double room = rect.Width - 2 * pad;
            if (isNumber && ft.Width > room)
            {
                // Numbers never get cut off: Excel shows #### instead.
                ft = new FormattedText(new string('#', Math.Max(1, (int)(room / (7 * Zoom)))), CultureInfo.CurrentUICulture, FlowDirection.LeftToRight, face, FontPx(cell), brush, dpi);
            }
            var clip = rect;
            if (!isNumber && align == HAlign.Left && ft.Width > room)
            {
                // Text spills into empty cells on its right.
                int c = at.Col + 1;
                while (c < Cols && ft.Width > clip.Width - 2 * pad && Sheet[new CellRef(at.Row, c)] is not { IsEmpty: false })
                {
                    clip.Width += ColW(c);
                    c++;
                }
            }
            double x = align switch
            {
                HAlign.Right => rect.Right - pad - ft.Width,
                HAlign.Center => rect.X + (rect.Width - ft.Width) / 2,
                _ => rect.X + pad,
            };
            double y = rect.Y + (rect.Height - ft.Height) / 2;
            dc.PushClip(new RectangleGeometry(new Rect(clip.X + 1, clip.Y, Math.Max(0, clip.Width - 2), clip.Height)));
            dc.DrawText(ft, new Point(Math.Round(x), Math.Round(y)));
            dc.Pop();
        }
    }
}

/// <summary>Draws the selection over the sheet: a see-through fill, the active cell left clear, an accent outline and
/// the little fill handle in the corner.</summary>
public sealed class SelectionLayer : FrameworkElement
{
    private readonly SheetCanvas _canvas;
    public CellRange Selection { get; private set; }
    public CellRef Active { get; private set; }

    public SelectionLayer(SheetCanvas canvas)
    {
        _canvas = canvas;
        IsHitTestVisible = false;
        Loaded += (_, _) => App.ThemeChanged += OnTheme;
        Unloaded += (_, _) => App.ThemeChanged -= OnTheme;
    }

    private void OnTheme(object? sender, EventArgs e) => InvalidateVisual();

    public void Set(CellRef active, CellRange selection)
    {
        Active = active;
        Selection = selection;
        InvalidateVisual();
    }

    protected override Size MeasureOverride(Size availableSize) => new(_canvas.TotalWidth, _canvas.TotalHeight);

    protected override void OnRender(DrawingContext dc)
    {
        var accent = SheetCanvas.Res("Brush.Accent");
        var range = _canvas.RangeRect(Selection);
        var active = _canvas.CellRect(Active);
        if (!Selection.IsSingle)
            dc.DrawGeometry(SheetCanvas.Res("Brush.SelectionFill"), null,
                new CombinedGeometry(GeometryCombineMode.Exclude, new RectangleGeometry(range), new RectangleGeometry(active)));
        double t = 2;
        var outline = new Rect(range.X - 1, range.Y - 1, range.Width + 1, range.Height + 1);
        var pen = new Pen(accent, t);
        pen.Freeze();
        dc.DrawRectangle(null, pen, outline);
        if (!Selection.IsSingle)
        {
            var thin = new Pen(accent, 1);
            thin.Freeze();
            dc.DrawRectangle(null, thin, new Rect(active.X + 0.5, active.Y + 0.5, active.Width - 2, active.Height - 2));
        }
        // Fill handle (dragging it to fill a series is coming soon)
        double h = 7;
        dc.DrawRectangle(SheetCanvas.Res("Brush.Surface"), null, new Rect(outline.Right - h / 2 - 1.5, outline.Bottom - h / 2 - 1.5, h + 3, h + 3));
        dc.DrawRectangle(accent, null, new Rect(outline.Right - h / 2, outline.Bottom - h / 2, h, h));
    }
}

/// <summary>The column letters (A, B, C…) or row numbers (1, 2, 3…) along the grid, with the selected ones highlighted.</summary>
public sealed class HeaderStrip : FrameworkElement
{
    public const double ColumnHeaderHeight = 26, RowHeaderWidth = 48;

    private readonly SheetCanvas _canvas;
    private readonly bool _columns;
    private CellRange _selection;
    private bool _whole;

    public HeaderStrip(SheetCanvas canvas, bool columns)
    {
        _canvas = canvas;
        _columns = columns;
        SnapsToDevicePixels = true;
        Loaded += (_, _) => App.ThemeChanged += OnTheme;
        Unloaded += (_, _) => App.ThemeChanged -= OnTheme;
    }

    private void OnTheme(object? sender, EventArgs e) => InvalidateVisual();

    /// <summary><paramref name="whole"/>: the selection is whole columns (or rows), so their headers are filled in.</summary>
    public void Set(CellRange selection, bool whole)
    {
        _selection = selection;
        _whole = whole;
        InvalidateVisual();
    }

    public void Refresh() { InvalidateMeasure(); InvalidateVisual(); }

    // A little extra room so the strip still lines up when the sheet's scroll bar takes space at the end.
    protected override Size MeasureOverride(Size availableSize) => _columns
        ? new Size(_canvas.TotalWidth + 40, Math.Round(ColumnHeaderHeight * _canvas.Zoom))
        : new Size(Math.Round(RowHeaderWidth * _canvas.Zoom), _canvas.TotalHeight + 40);

    /// <summary>The column (or row) index under a point.</summary>
    public int IndexAt(Point p) => _columns ? _canvas.HitTest(new Point(p.X, 0)).Col : _canvas.HitTest(new Point(0, p.Y)).Row;

    protected override void OnRender(DrawingContext dc)
    {
        double dpi = VisualTreeHelper.GetDpi(this).PixelsPerDip;
        var bg = SheetCanvas.Res("Brush.SurfaceAlt");
        var line = SheetCanvas.Res("Brush.Border");
        var active = SheetCanvas.Res("Brush.HeaderActive");
        var accent = SheetCanvas.Res("Brush.Accent");
        var text = SheetCanvas.Res("Brush.TextMuted");
        var face = new Typeface("Segoe UI");
        var faceBold = new Typeface(new FontFamily("Segoe UI"), FontStyles.Normal, FontWeights.SemiBold, FontStretches.Normal);
        double size = 12 * _canvas.Zoom;
        dc.DrawRectangle(bg, null, new Rect(RenderSize));
        int count = _columns ? _canvas.Cols : _canvas.Rows;
        for (int i = 0; i < count; i++)
        {
            Rect r = _columns
                ? new Rect(_canvas.ColX(i), 0, _canvas.ColW(i), ActualHeight)
                : new Rect(0, _canvas.RowY(i), ActualWidth, _canvas.RowH(i));
            bool selected = _columns ? i >= _selection.Left && i <= _selection.Right : i >= _selection.Top && i <= _selection.Bottom;
            if (selected)
            {
                dc.DrawRectangle(_whole ? accent : active, null, r);
                if (!_whole)
                    dc.DrawRectangle(accent, null, _columns ? new Rect(r.X, r.Bottom - 2, r.Width, 2) : new Rect(r.Right - 2, r.Y, 2, r.Height));
            }
            dc.DrawRectangle(line, null, _columns ? new Rect(r.Right - 1, 0, 1, r.Height) : new Rect(0, r.Bottom - 1, r.Width, 1));
            string label = _columns ? CellRef.ColName(i) : (i + 1).ToString(CultureInfo.InvariantCulture);
            Brush brush = selected ? _whole ? SheetCanvas.Res("Brush.AccentText") : accent : text;
            var ft = new FormattedText(label, CultureInfo.CurrentUICulture, FlowDirection.LeftToRight, selected ? faceBold : face, size, brush, dpi);
            dc.DrawText(ft, new Point(Math.Round(r.X + (r.Width - ft.Width) / 2), Math.Round(r.Y + (r.Height - ft.Height) / 2)));
        }
        dc.DrawRectangle(line, null, _columns ? new Rect(0, ActualHeight - 1, ActualWidth, 1) : new Rect(ActualWidth - 1, 0, 1, ActualHeight));
    }
}

/// <summary>Adjusts the sample sheets' colors for dark mode: pale fills become deep tints, dark text becomes light.</summary>
public static class Tone
{
    private static readonly Dictionary<(string, bool, bool, bool), Brush> Cache = [];

    public static Brush Brush(string hex, bool dark, bool fill, bool onFill = false)
    {
        var key = (hex, dark, fill, onFill);
        if (Cache.TryGetValue(key, out var b)) return b;
        var c = (Color)ColorConverter.ConvertFromString(hex);
        if (dark)
        {
            ToHsl(c, out double h, out double s, out double l);
            if (fill && l > 0.7) c = FromHsl(h, Math.Min(s, 0.45), 0.17);           // pastel fill -> deep tint
            else if (!fill && !onFill && l < 0.55) c = FromHsl(h, Math.Min(s, 0.7), 0.7); // dark text -> light text
        }
        var brush = new SolidColorBrush(c);
        brush.Freeze();
        return Cache[key] = brush;
    }

    private static void ToHsl(Color c, out double h, out double s, out double l)
    {
        double r = c.R / 255.0, g = c.G / 255.0, b = c.B / 255.0;
        double max = Math.Max(r, Math.Max(g, b)), min = Math.Min(r, Math.Min(g, b));
        l = (max + min) / 2;
        if (max == min) { h = s = 0; return; }
        double d = max - min;
        s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
        h = max == r ? (g - b) / d + (g < b ? 6 : 0) : max == g ? (b - r) / d + 2 : (r - g) / d + 4;
        h /= 6;
    }

    private static Color FromHsl(double h, double s, double l)
    {
        double q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q;
        static double Hue(double lo, double hi, double t)
        {
            if (t < 0) t += 1;
            if (t > 1) t -= 1;
            if (t < 1.0 / 6) return lo + (hi - lo) * 6 * t;
            if (t < 0.5) return hi;
            if (t < 2.0 / 3) return lo + (hi - lo) * (2.0 / 3 - t) * 6;
            return lo;
        }
        return Color.FromRgb((byte)Math.Round(Hue(p, q, h + 1.0 / 3) * 255), (byte)Math.Round(Hue(p, q, h) * 255), (byte)Math.Round(Hue(p, q, h - 1.0 / 3) * 255));
    }
}
