using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using GridHawk.Models;

namespace GridHawk.Views;

/// <summary>Draws one chart from its workbook's cells: column, bar, line, pie or doughnut, with axes, gridlines and
/// a tooltip for whatever is under the mouse.</summary>
public sealed class ChartControl : FrameworkElement
{
    /// <summary>Series colors, the same in light and dark mode.</summary>
    public static readonly string[] Palette = ["#1F9D5A", "#F2A93B", "#3B82F6", "#8B5CF6", "#EF4444", "#14B8A6", "#EC4899", "#64748B", "#84CC16", "#0EA5E9"];

    public ChartDef Chart { get; }
    public string[] Labels { get; }
    public double[][] Series { get; }

    private int _hover = -1;
    private Rect _plot;
    private Point _pieCenter;
    private double _pieRadius;
    private readonly ToolTip _tip = new() { Placement = System.Windows.Controls.Primitives.PlacementMode.Mouse };

    public bool IsRound => Chart.Kind is ChartKind.Pie or ChartKind.Doughnut;

    public ChartControl(ChartDef chart)
    {
        Chart = chart;
        Labels = chart.CategoryLabels();
        Series = Enumerable.Range(0, chart.Series.Length).Select(chart.SeriesValues).ToArray();
        ToolTip = _tip;
        ToolTipService.SetInitialShowDelay(this, 0);
        ToolTipService.SetBetweenShowDelay(this, 0);
        _tip.IsEnabled = false;
        MinHeight = 220;
        Loaded += (_, _) => App.ThemeChanged += OnTheme;
        Unloaded += (_, _) => App.ThemeChanged -= OnTheme;
    }

    private void OnTheme(object? sender, EventArgs e) => InvalidateVisual();

    public static Brush ColorFor(int i)
    {
        var b = new SolidColorBrush((Color)ColorConverter.ConvertFromString(Palette[i % Palette.Length]));
        b.Freeze();
        return b;
    }

    /// <summary>Legend entries: series names, or the slice names for a pie.</summary>
    public IEnumerable<(string Name, Brush Brush)> Legend => IsRound
        ? Labels.Select((l, i) => (l, ColorFor(i)))
        : Chart.Series.Select((s, i) => (s.Name, ColorFor(i)));

    private string Fmt(double v) => Values.Show(v, Chart.Format == NumFmt.Integer ? NumFmt.Integer : Chart.Format);

    /// <summary>A round step for the value axis (1, 2, 2.5 or 5 times a power of ten).</summary>
    public static double NiceStep(double range, int ticks = 5)
    {
        if (range <= 0) return 1;
        double raw = range / ticks;
        double mag = Math.Pow(10, Math.Floor(Math.Log10(raw)));
        double n = raw / mag;
        double nice = n <= 1 ? 1 : n <= 2 ? 2 : n <= 2.5 ? 2.5 : n <= 5 ? 5 : 10;
        return nice * mag;
    }

    private FormattedText Txt(string s, double size, Brush brush, bool bold = false) =>
        new(s, CultureInfo.CurrentUICulture, FlowDirection.LeftToRight,
            new Typeface(new FontFamily("Segoe UI"), FontStyles.Normal, bold ? FontWeights.SemiBold : FontWeights.Normal, FontStretches.Normal),
            size, brush, VisualTreeHelper.GetDpi(this).PixelsPerDip);

    protected override void OnRender(DrawingContext dc)
    {
        dc.DrawRectangle(Brushes.Transparent, null, new Rect(RenderSize)); // so the whole area gets mouse events
        if (ActualWidth < 60 || ActualHeight < 60 || Labels.Length == 0) return;
        if (IsRound) DrawRound(dc); else DrawAxes(dc);
    }

    private void DrawAxes(DrawingContext dc)
    {
        var muted = SheetCanvas.Res("Brush.TextMuted");
        var grid = SheetCanvas.Res("Brush.Border");
        var hoverBand = SheetCanvas.Res("Brush.AccentSoft");
        bool bar = Chart.Kind == ChartKind.Bar;
        double max = Math.Max(0, Series.SelectMany(s => s).DefaultIfEmpty(0).Max());
        double min = Math.Min(0, Series.SelectMany(s => s).DefaultIfEmpty(0).Min());
        double step = NiceStep(max - min);
        double top = Math.Ceiling(max / step) * step, bottom = Math.Floor(min / step) * step;
        if (top == bottom) top = bottom + step;
        int ticks = (int)Math.Round((top - bottom) / step);

        // Room for labels
        double valueLabelW = Enumerable.Range(0, ticks + 1).Max(i => Txt(Values.Short(bottom + i * step, Chart.Format), 11, muted).Width);
        double catLabelW = bar ? Math.Max(20, Math.Min(150, Labels.Max(l => Txt(l, 11.5, muted).Width))) : 0;
        double left = bar ? catLabelW + 12 : valueLabelW + 10;
        _plot = new Rect(left, 8, Math.Max(10, ActualWidth - left - 12), Math.Max(10, ActualHeight - 8 - 26));

        int n = Labels.Length;
        // Hover band
        if (_hover >= 0 && _hover < n)
        {
            var band = bar
                ? new Rect(_plot.X, _plot.Y + _hover * _plot.Height / n, _plot.Width, _plot.Height / n)
                : new Rect(_plot.X + _hover * _plot.Width / n, _plot.Y, _plot.Width / n, _plot.Height);
            dc.DrawRectangle(hoverBand, null, band);
        }

        // Value gridlines and labels
        for (int i = 0; i <= ticks; i++)
        {
            double v = bottom + i * step;
            var label = Txt(Values.Short(v, Chart.Format), 11, muted);
            if (bar)
            {
                double x = _plot.X + (v - bottom) / (top - bottom) * _plot.Width;
                dc.DrawRectangle(grid, null, new Rect(Math.Round(x), _plot.Y, 1, _plot.Height));
                dc.DrawText(label, new Point(Math.Round(Math.Clamp(x - label.Width / 2, 0, ActualWidth - label.Width)), _plot.Bottom + 6));
            }
            else
            {
                double y = _plot.Bottom - (v - bottom) / (top - bottom) * _plot.Height;
                dc.DrawRectangle(grid, null, new Rect(_plot.X, Math.Round(y), _plot.Width, 1));
                dc.DrawText(label, new Point(_plot.X - 8 - label.Width, Math.Round(y - label.Height / 2)));
            }
        }

        // Category labels (skipping some when they don't fit)
        double slot = (bar ? _plot.Height : _plot.Width) / n;
        int every = 1;
        if (!bar)
        {
            double widest = Labels.Max(l => Txt(l, 11, muted).Width) + 10;
            every = Math.Max(1, (int)Math.Ceiling(widest / slot));
            if (every > 1 && slot * every < 70) every = Math.Max(every, (int)Math.Ceiling(70 / slot));
        }
        for (int i = 0; i < n; i += every)
        {
            if (bar)
            {
                var t = Txt(Labels[i], 11.5, muted);
                t.MaxTextWidth = catLabelW;
                t.MaxLineCount = 1;
                t.Trimming = TextTrimming.CharacterEllipsis;
                dc.DrawText(t, new Point(_plot.X - 10 - Math.Min(t.Width, catLabelW), Math.Round(_plot.Y + i * slot + (slot - t.Height) / 2)));
            }
            else
            {
                var t = Txt(Labels[i], 11, muted);
                double room = slot * every - 4;
                if (t.Width > room) { t.MaxTextWidth = Math.Max(10, room); t.MaxLineCount = 1; t.Trimming = TextTrimming.CharacterEllipsis; }
                double w = Math.Min(t.Width, room);
                dc.DrawText(t, new Point(Math.Round(_plot.X + i * slot + (slot - w) / 2), _plot.Bottom + 6));
            }
        }

        double Pos(double v) => bar ? _plot.X + (v - bottom) / (top - bottom) * _plot.Width : _plot.Bottom - (v - bottom) / (top - bottom) * _plot.Height;
        double zero = Pos(0);

        if (Chart.Kind == ChartKind.Line)
        {
            for (int s = 0; s < Series.Length; s++)
            {
                var brush = ColorFor(s);
                var pen = new Pen(brush, 2.5) { LineJoin = PenLineJoin.Round };
                pen.Freeze();
                var geo = new StreamGeometry();
                using (var ctx = geo.Open())
                {
                    for (int i = 0; i < n && i < Series[s].Length; i++)
                    {
                        var p = new Point(_plot.X + (i + 0.5) * slot, Pos(Series[s][i]));
                        if (i == 0) ctx.BeginFigure(p, false, false); else ctx.LineTo(p, true, true);
                    }
                }
                geo.Freeze();
                dc.DrawGeometry(null, pen, geo);
                var surface = SheetCanvas.Res("Brush.Surface");
                var ring = new Pen(brush, 2);
                ring.Freeze();
                for (int i = 0; i < n && i < Series[s].Length; i++)
                    dc.DrawEllipse(surface, ring, new Point(_plot.X + (i + 0.5) * slot, Pos(Series[s][i])), i == _hover ? 5 : 3.5, i == _hover ? 5 : 3.5);
            }
            return;
        }

        // Clustered columns / bars
        int k = Series.Length;
        double groupW = slot * 0.72;
        double barW = groupW / k;
        for (int i = 0; i < n; i++)
            for (int s = 0; s < k; s++)
            {
                if (i >= Series[s].Length) continue;
                double v = Pos(Series[s][i]);
                double start = (bar ? _plot.Y : _plot.X) + i * slot + (slot - groupW) / 2 + s * barW;
                var r = bar
                    ? new Rect(Math.Min(zero, v), start + 1, Math.Max(1, Math.Abs(v - zero)), Math.Max(1, barW - 2))
                    : new Rect(start + 1, Math.Min(zero, v), Math.Max(1, barW - 2), Math.Max(1, Math.Abs(v - zero)));
                double radius = Math.Min(4, Math.Min(r.Width, r.Height) / 2);
                dc.DrawRoundedRectangle(ColorFor(s), null, r, radius, radius);
            }
        dc.DrawRectangle(muted, null, bar ? new Rect(Math.Round(zero), _plot.Y, 1, _plot.Height) : new Rect(_plot.X, Math.Round(zero), _plot.Width, 1));
    }

    private void DrawRound(DrawingContext dc)
    {
        var values = Series[0].Select(v => Math.Max(0, v)).ToArray();
        double total = values.Sum();
        double size = Math.Min(ActualWidth, ActualHeight) - 16;
        _pieRadius = size / 2;
        _pieCenter = new Point(ActualWidth / 2, ActualHeight / 2);
        var surface = SheetCanvas.Res("Brush.Surface");
        if (total <= 0) return;
        var sep = new Pen(surface, 2);
        sep.Freeze();
        double angle = -90;
        bool doughnut = Chart.Kind == ChartKind.Doughnut;
        double inner = doughnut ? _pieRadius * 0.58 : 0;
        for (int i = 0; i < values.Length; i++)
        {
            double sweep = values[i] / total * 360;
            if (sweep <= 0) continue;
            double grow = i == _hover ? 6 : 0;
            dc.DrawGeometry(ColorFor(i), sep, Slice(_pieCenter, _pieRadius + grow, inner, angle, sweep));
            // Percent label on big slices
            if (sweep >= 24)
            {
                double mid = (angle + sweep / 2) * Math.PI / 180;
                double rr = doughnut ? (_pieRadius + inner) / 2 : _pieRadius * 0.64;
                var t = Txt($"{values[i] / total:0%}", 11.5, Brushes.White, bold: true);
                dc.DrawText(t, new Point(_pieCenter.X + rr * Math.Cos(mid) - t.Width / 2, _pieCenter.Y + rr * Math.Sin(mid) - t.Height / 2));
            }
            angle += sweep;
        }
        if (doughnut)
        {
            var text = SheetCanvas.Res("Brush.Text");
            var muted = SheetCanvas.Res("Brush.TextMuted");
            var big = Txt(Values.Short(total, Chart.Format), Math.Max(14, _pieRadius * 0.24), text, bold: true);
            var small = Txt("Total", 11.5, muted);
            dc.DrawText(big, new Point(_pieCenter.X - big.Width / 2, _pieCenter.Y - big.Height / 2 - 6));
            dc.DrawText(small, new Point(_pieCenter.X - small.Width / 2, _pieCenter.Y + big.Height / 2 - 6));
        }
    }

    private static Geometry Slice(Point c, double r, double inner, double startDeg, double sweepDeg)
    {
        if (sweepDeg >= 359.99) sweepDeg = 359.99;
        double a0 = startDeg * Math.PI / 180, a1 = (startDeg + sweepDeg) * Math.PI / 180;
        Point P(double rad, double a) => new(c.X + rad * Math.Cos(a), c.Y + rad * Math.Sin(a));
        bool large = sweepDeg > 180;
        var g = new StreamGeometry();
        using (var ctx = g.Open())
        {
            if (inner > 0)
            {
                ctx.BeginFigure(P(r, a0), true, true);
                ctx.ArcTo(P(r, a1), new Size(r, r), 0, large, SweepDirection.Clockwise, true, true);
                ctx.LineTo(P(inner, a1), true, true);
                ctx.ArcTo(P(inner, a0), new Size(inner, inner), 0, large, SweepDirection.Counterclockwise, true, true);
            }
            else
            {
                ctx.BeginFigure(c, true, true);
                ctx.LineTo(P(r, a0), true, true);
                ctx.ArcTo(P(r, a1), new Size(r, r), 0, large, SweepDirection.Clockwise, true, true);
            }
        }
        g.Freeze();
        return g;
    }

    // ----- Hover -----

    /// <summary>The category (or slice) under a point, or -1.</summary>
    public int IndexAt(Point p)
    {
        int n = Labels.Length;
        if (n == 0) return -1;
        if (IsRound)
        {
            double dx = p.X - _pieCenter.X, dy = p.Y - _pieCenter.Y;
            double dist = Math.Sqrt(dx * dx + dy * dy);
            double inner = Chart.Kind == ChartKind.Doughnut ? _pieRadius * 0.58 : 0;
            if (dist > _pieRadius + 6 || dist < inner) return -1;
            double deg = (Math.Atan2(dy, dx) * 180 / Math.PI + 90 + 360) % 360;
            var values = Series[0].Select(v => Math.Max(0, v)).ToArray();
            double total = values.Sum(), acc = 0;
            for (int i = 0; i < values.Length; i++)
            {
                acc += values[i] / total * 360;
                if (deg <= acc) return i;
            }
            return -1;
        }
        if (!_plot.Contains(p)) return -1;
        int idx = Chart.Kind == ChartKind.Bar ? (int)((p.Y - _plot.Y) / (_plot.Height / n)) : (int)((p.X - _plot.X) / (_plot.Width / n));
        return Math.Clamp(idx, 0, n - 1);
    }

    /// <summary>Tooltip text for a category: its label and every series' value.</summary>
    public string Describe(int i)
    {
        if (i < 0 || i >= Labels.Length) return "";
        if (IsRound)
        {
            double total = Series[0].Where(v => v > 0).Sum();
            return $"{Labels[i]}\n{Fmt(Series[0][i])} ({(total > 0 ? Series[0][i] / total : 0):0.0%})";
        }
        return Labels[i] + string.Concat(Chart.Series.Select((s, k) => $"\n{s.Name}: {(i < Series[k].Length ? Fmt(Series[k][i]) : "—")}"));
    }

    protected override void OnMouseMove(MouseEventArgs e)
    {
        base.OnMouseMove(e);
        int i = IndexAt(e.GetPosition(this));
        if (i == _hover) return;
        _hover = i;
        _tip.Content = Describe(i);
        _tip.IsEnabled = i >= 0;
        _tip.IsOpen = i >= 0;
        InvalidateVisual();
    }

    protected override void OnMouseLeave(MouseEventArgs e)
    {
        base.OnMouseLeave(e);
        _hover = -1;
        _tip.IsOpen = false;
        _tip.IsEnabled = false;
        InvalidateVisual();
    }
}
