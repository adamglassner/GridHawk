using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using GridHawk.Models;
using GridHawk.Services;

namespace GridHawk.Views;

/// <summary>Charts: every chart in a workbook, drawn live from its cells, with "Show data" to jump to the cells behind
/// it. Creating and editing charts are coming soon.</summary>
public sealed class ChartsView : UserControl
{
    public Workbook Workbook { get; private set; }
    public int ChartCount { get; private set; }
    public List<ChartControl> Drawn { get; } = [];

    private readonly UniformGrid _cards = new() { Columns = 2, Margin = new Thickness(0, 0, -16, 0) };
    private readonly Dictionary<Workbook, RadioButton> _chips = [];
    private readonly TextBlock _subtitle = new() { FontSize = 14, Margin = new Thickness(0, 4, 0, 0) };

    public static readonly (string Name, string Glyph)[] MoreTypes =
    [
        ("Area", Ic.ChartArea), ("Scatter", Ic.ChartScatter), ("Histogram", Ic.Histogram), ("Waterfall", Ic.Waterfall),
        ("Treemap", Ic.Treemap), ("Funnel", Ic.Funnel), ("Combo", Ic.Charts), ("Sparklines", Ic.Trending),
    ];

    public ChartsView(Workbook workbook)
    {
        Workbook = workbook;
        var root = new StackPanel();
        root.Children.Add(Header());
        root.Children.Add(Chips());
        root.Children.Add(_cards);
        root.Children.Add(MoreTypesCard());
        Content = root;
        Build();
    }

    public void SetWorkbook(Workbook workbook)
    {
        Workbook = workbook;
        MainWindow.Instance?.SetCurrentWorkbook(workbook);
        if (_chips.TryGetValue(workbook, out var rb)) rb.IsChecked = true;
        Build();
    }

    private FrameworkElement Header()
    {
        var header = new DockPanel { Margin = new Thickness(0, 0, 0, 18) };
        var buttons = new StackPanel { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Center };
        var open = new Button { Style = Ui.S("GhostButton"), Margin = new Thickness(0, 0, 8, 0) };
        open.Content = new StackPanel { Orientation = Orientation.Horizontal }.Also(sp =>
        {
            sp.Children.Add(Ui.Icon(Ic.Grid, 15).Also(i => i.Margin = new Thickness(0, 0, 7, 0)));
            sp.Children.Add(new TextBlock { Text = "Open sheets", VerticalAlignment = VerticalAlignment.Center });
        });
        open.Click += (_, _) => MainWindow.Instance?.OpenWorkbook(Workbook);
        buttons.Children.Add(open);
        buttons.Children.Add(Ui.SoonButton("Inserting charts", Ic.Add, "New chart", "PrimaryButton"));
        DockPanel.SetDock(buttons, Dock.Right);
        header.Children.Add(buttons);

        var tile = new Border { Width = 56, Height = 56, CornerRadius = new CornerRadius(14), Margin = new Thickness(0, 0, 16, 0) };
        tile.SetResourceReference(Border.BackgroundProperty, "Brush.AccentSoft");
        tile.Child = Ui.Icon(Ic.ChartColumn, 24, "Brush.Accent").Also(i => i.HorizontalAlignment = HorizontalAlignment.Center);
        header.Children.Add(tile);
        var titles = new StackPanel { VerticalAlignment = VerticalAlignment.Center };
        var titleRow = new StackPanel { Orientation = Orientation.Horizontal };
        titleRow.Children.Add(new TextBlock { Text = "Charts", Style = Ui.S("PageTitle") });
        titleRow.Children.Add(Ui.Pill("PREVIEW").Also(p => p.Margin = new Thickness(12, 0, 0, 0)));
        titles.Children.Add(titleRow);
        _subtitle.SetResourceReference(TextBlock.ForegroundProperty, "Brush.TextMuted");
        titles.Children.Add(_subtitle);
        header.Children.Add(titles);
        return header;
    }

    private FrameworkElement Chips()
    {
        var wrap = new WrapPanel { Margin = new Thickness(0, 0, 0, 14) };
        foreach (var wb in SampleWorkbooks.Recent)
        {
            var content = new StackPanel { Orientation = Orientation.Horizontal };
            content.Children.Add(Ui.Dot(wb.Color, 8).Also(d => d.Margin = new Thickness(0, 0, 8, 0)));
            content.Children.Add(new TextBlock { Text = wb.Title, VerticalAlignment = VerticalAlignment.Center });
            content.Children.Add(new TextBlock { Text = wb.Charts.Length.ToString(), Opacity = 0.65, Margin = new Thickness(7, 0, 0, 0), VerticalAlignment = VerticalAlignment.Center });
            var rb = new RadioButton { Style = Ui.S("ChipRadio"), Content = content, GroupName = "ChartWorkbook" + GetHashCode(), IsChecked = wb == Workbook };
            var target = wb;
            rb.Checked += (_, _) => { if (target != Workbook) SetWorkbook(target); };
            System.Windows.Automation.AutomationProperties.SetName(rb, wb.Title);
            _chips[wb] = rb;
            wrap.Children.Add(rb);
        }
        return wrap;
    }

    private void Build()
    {
        _cards.Children.Clear();
        Drawn.Clear();
        ChartCount = 0;
        _subtitle.Text = $"{Workbook.Charts.Length} charts in {Workbook.Title}, drawn from its cells. Hover over a chart to see the numbers.";
        foreach (var chart in Workbook.Charts)
        {
            _cards.Children.Add(ChartCard(chart).Also(c => c.Margin = new Thickness(0, 0, 16, 16)));
            ChartCount++;
        }
    }

    private FrameworkElement ChartCard(ChartDef chart)
    {
        var dock = new DockPanel();

        var head = new DockPanel { Margin = new Thickness(0, 0, 0, 4) };
        var more = new Button { Style = Ui.S("BaseButton"), Padding = new Thickness(6), MinHeight = 30, MinWidth = 30, Content = Ui.Icon(Ic.More, 15), ToolTip = "More" };
        more.SetResourceReference(ForegroundProperty, "Brush.TextMuted");
        more.Click += (_, _) =>
        {
            var menu = new ContextMenu { PlacementTarget = more, Placement = PlacementMode.Bottom };
            foreach (var (label, feature) in new[] { ("Edit chart", "Editing charts"), ("Change chart type", "Changing chart types"), ("Chart styles", "Chart styles"), ("Copy as picture", "Copying charts"), ("Move to its own sheet", "Chart sheets"), ("Delete", "Deleting charts") })
            {
                var item = new MenuItem { Header = label };
                item.Click += (_, _) => Toaster.Soon(feature);
                menu.Items.Add(item);
            }
            menu.IsOpen = true;
        };
        System.Windows.Automation.AutomationProperties.SetName(more, $"More for {chart.Title}");
        DockPanel.SetDock(more, Dock.Right);
        head.Children.Add(more);
        head.Children.Add(Ui.Icon(chart.Glyph, 16, "Brush.Accent").Also(i => { i.Margin = new Thickness(0, 0, 9, 0); DockPanel.SetDock(i, Dock.Left); }));
        head.Children.Add(Ui.Text(chart.Title, size: 16, weight: FontWeights.Bold).Also(t => t.SetResourceReference(TextBlock.FontFamilyProperty, "DisplayFont")));
        DockPanel.SetDock(head, Dock.Top);
        dock.Children.Add(head);

        var sub = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(25, 0, 0, 12) };
        sub.Children.Add(Ui.Chip(chart.KindText));
        sub.Children.Add(Ui.Text(chart.Description, muted: true, size: 12.5).Also(t => t.Margin = new Thickness(10, 0, 0, 0)));
        DockPanel.SetDock(sub, Dock.Top);
        dock.Children.Add(sub);

        var control = new ChartControl(chart) { Height = 270 };
        Drawn.Add(control);

        // Footer: legend, the cells it uses and Show data
        var foot = new DockPanel { Margin = new Thickness(0, 12, 0, 0) };
        var show = new Button { Style = Ui.S("LinkButton"), ToolTip = $"Select {chart.SourceText} in {chart.Sheet}" };
        show.Content = new StackPanel { Orientation = Orientation.Horizontal }.Also(sp =>
        {
            sp.Children.Add(Ui.Icon(Ic.Grid, 13).Also(i => i.Margin = new Thickness(0, 0, 6, 0)));
            sp.Children.Add(new TextBlock { Text = "Show data", VerticalAlignment = VerticalAlignment.Center });
        });
        show.Click += (_, _) => MainWindow.Instance?.OpenSheet(chart.SourceSheet, chart.DataRange);
        System.Windows.Automation.AutomationProperties.SetName(show, $"Show data for {chart.Title}");
        DockPanel.SetDock(show, Dock.Right);
        foot.Children.Add(show);
        foot.Children.Add(Ui.Text(chart.SourceText, muted: true, size: 12).Also(t => { t.FontFamily = new System.Windows.Media.FontFamily("Cascadia Mono, Consolas, Segoe UI"); t.Margin = new Thickness(12, 0, 8, 0); DockPanel.SetDock(t, Dock.Right); }));
        var legend = new WrapPanel { VerticalAlignment = VerticalAlignment.Center };
        foreach (var (name, brush) in control.Legend)
        {
            var item = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 2, 14, 2) };
            item.Children.Add(new Border { Width = 10, Height = 10, CornerRadius = new CornerRadius(3), Background = brush, Margin = new Thickness(0, 0, 6, 0), VerticalAlignment = VerticalAlignment.Center });
            item.Children.Add(Ui.Text(name, size: 12));
            legend.Children.Add(item);
        }
        foot.Children.Add(legend);
        DockPanel.SetDock(foot, Dock.Bottom);
        dock.Children.Add(foot);
        dock.Children.Add(control);

        return Ui.Card(dock, new Thickness(20, 16, 16, 16));
    }

    private static FrameworkElement MoreTypesCard()
    {
        var sp = new StackPanel();
        sp.Children.Add(Ui.CardHeader(Ic.Charts, "More chart types", "COMING SOON"));
        var grid = new UniformGrid { Columns = 8 };
        foreach (var (name, glyph) in MoreTypes)
        {
            var c = new StackPanel { HorizontalAlignment = HorizontalAlignment.Center };
            var tile = new Border { Width = 44, Height = 44, CornerRadius = new CornerRadius(11), HorizontalAlignment = HorizontalAlignment.Center, Margin = new Thickness(0, 0, 0, 8) };
            tile.SetResourceReference(Border.BackgroundProperty, "Brush.AccentSoft");
            tile.Child = Ui.Icon(glyph, 20, "Brush.Accent").Also(i => i.HorizontalAlignment = HorizontalAlignment.Center);
            c.Children.Add(tile);
            c.Children.Add(Ui.Text(name, size: 12.5).Also(t => t.HorizontalAlignment = HorizontalAlignment.Center));
            var b = new Button { Style = Ui.S("BaseButton"), Content = c, Padding = new Thickness(6, 10, 6, 10), Tag = $"{name} charts" };
            b.Click += (s, _) => Toaster.Soon(s);
            System.Windows.Automation.AutomationProperties.SetName(b, $"{name} chart");
            grid.Children.Add(b);
        }
        sp.Children.Add(grid);
        return Ui.Card(sp).Also(c => c.Margin = new Thickness(0, 2, 0, 0));
    }
}
