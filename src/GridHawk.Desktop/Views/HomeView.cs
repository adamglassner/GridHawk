using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using GridHawk.Models;
using GridHawk.Services;

namespace GridHawk.Views;

/// <summary>Home: greeting with quick actions, recent workbooks (with a peek at their first sheet), recently edited
/// sheets, charts and templates. Uses the sample workbooks.</summary>
public sealed class HomeView : UserControl
{
    public HomeView()
    {
        var root = new StackPanel();
        root.Children.Add(Hero());

        root.Children.Add(SectionHeader("Recent workbooks", "All workbooks", () => MainWindow.Instance?.GoTo("workbooks")));
        var recent = SampleWorkbooks.Recent.Take(4).ToList();
        var cards = new UniformGrid { Columns = recent.Count, Margin = new Thickness(0, 0, -14, 22) };
        foreach (var w in recent) cards.Children.Add(WorkbookCard(w).Also(c => c.Margin = new Thickness(0, 0, 14, 0)));
        root.Children.Add(cards);

        var mid = new Grid { Margin = new Thickness(0, 0, 0, 18) };
        mid.ColumnDefinitions.Add(new ColumnDefinition());
        mid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(18) });
        mid.ColumnDefinitions.Add(new ColumnDefinition());
        mid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(18) });
        mid.ColumnDefinitions.Add(new ColumnDefinition());
        mid.Children.Add(RecentSheets().At(0));
        mid.Children.Add(ChartsCard().At(2));
        mid.Children.Add(TemplatesCard().At(4));
        root.Children.Add(mid);
        Content = root;
    }

    private static FrameworkElement Hero()
    {
        var hero = new Border { CornerRadius = new CornerRadius(18), Padding = new Thickness(30, 26, 30, 26), Margin = new Thickness(0, 0, 0, 26) };
        hero.SetResourceReference(Border.BackgroundProperty, "Brush.Hero");
        var dock = new DockPanel();

        var actions = new StackPanel { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Center };
        actions.Children.Add(HeroAction(Ic.Add, "Blank workbook", () => Toaster.Soon("Creating a new workbook")));
        actions.Children.Add(HeroAction(Ic.FolderOpen, "Open", () => Toaster.Soon("Opening your own Excel and CSV files")));
        actions.Children.Add(HeroAction(Ic.Grid, "Sheets", () => MainWindow.Instance?.GoTo("sheets")));
        actions.Children.Add(HeroAction(Ic.ChartColumn, "Charts", () => MainWindow.Instance?.GoTo("charts")));
        DockPanel.SetDock(actions, Dock.Right);
        dock.Children.Add(actions);

        var text = new StackPanel { VerticalAlignment = VerticalAlignment.Center };
        int hour = DateTime.Now.Hour;
        string greeting = hour < 12 ? "Good morning" : hour < 17 ? "Good afternoon" : "Good evening";
        var title = new TextBlock { Text = greeting, FontSize = 30, FontWeight = FontWeights.Bold };
        title.SetResourceReference(TextBlock.FontFamilyProperty, "DisplayFont");
        title.SetResourceReference(TextBlock.ForegroundProperty, "Brush.HeroText");
        text.Children.Add(title);
        var all = SampleWorkbooks.All;
        text.Children.Add(Ui.Text($"{DateTime.Now:dddd, MMMM d}", size: 14, brushKey: "Brush.HeroMuted").Also(t => t.Margin = new Thickness(0, 6, 0, 0)));
        text.Children.Add(Ui.Text($"{all.Length} sample workbooks · {all.Sum(w => w.Sheets.Length)} sheets · {all.Sum(w => w.FormulaCount)} formulas · {all.Sum(w => w.Charts.Length)} charts", size: 13, brushKey: "Brush.HeroMuted").Also(t => t.Margin = new Thickness(0, 3, 0, 0)));
        dock.Children.Add(text);
        hero.Child = dock;
        return hero;
    }

    private static Button HeroAction(string glyph, string label, Action click)
    {
        var b = new Button { Style = Ui.S("BaseButton"), Width = 112, Padding = new Thickness(8, 12, 8, 10), Margin = new Thickness(8, 0, 0, 0) };
        b.SetResourceReference(BackgroundProperty, "Brush.SidebarCard");
        var sp = new StackPanel();
        sp.Children.Add(Ui.Icon(glyph, 22, "Brush.Highlight").Also(i => i.HorizontalAlignment = HorizontalAlignment.Center));
        sp.Children.Add(Ui.Text(label, size: 12.5, brushKey: "Brush.HeroText").Also(t => { t.HorizontalAlignment = HorizontalAlignment.Center; t.Margin = new Thickness(0, 7, 0, 0); }));
        b.Content = sp;
        b.Click += (_, _) => click();
        System.Windows.Automation.AutomationProperties.SetName(b, label);
        return b;
    }

    private static DockPanel SectionHeader(string title, string? link, Action? onLink)
    {
        var dock = new DockPanel { Margin = new Thickness(0, 0, 0, 12) };
        if (link != null)
        {
            var b = new Button { Style = Ui.S("LinkButton"), Content = link };
            b.Click += (_, _) => onLink?.Invoke();
            DockPanel.SetDock(b, Dock.Right);
            dock.Children.Add(b);
        }
        dock.Children.Add(new TextBlock { Text = title, Style = Ui.S("CardTitle"), VerticalAlignment = VerticalAlignment.Center });
        return dock;
    }

    /// <summary>A little picture of the top-left corner of a workbook's first sheet, with real values.</summary>
    private static FrameworkElement MiniSheet(Workbook w)
    {
        var s = w.First;
        var used = s.UsedRange;
        // Skip title rows: start at the first row that has something in its second column (the header row).
        int start = Enumerable.Range(used.Top, used.RowCount).FirstOrDefault(r => s[new CellRef(r, used.Left + 1)] is { IsEmpty: false }, used.Top);
        int cols = Math.Min(3, used.ColCount);
        var g = new Grid { Margin = new Thickness(12, 12, 12, 0) };
        for (int c = 0; c < cols; c++) g.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(c == 0 ? 1.7 : 1, GridUnitType.Star) });
        for (int r = 0; r < 5; r++)
        {
            int row = start + r;
            bool head = r == 0;
            g.RowDefinitions.Add(new RowDefinition { Height = new GridLength(head ? 22 : 20) });
            var line = new Border { BorderThickness = new Thickness(0, 0, 0, 1), CornerRadius = head ? new CornerRadius(6, 6, 0, 0) : new CornerRadius(0) };
            if (head) line.Background = Ui.Hex(w.Color);
            else line.SetResourceReference(Border.BackgroundProperty, r % 2 == 1 ? "Brush.Surface" : "Brush.Bg");
            line.SetResourceReference(Border.BorderBrushProperty, "Brush.GridLine");
            Grid.SetColumnSpan(line, cols);
            g.Children.Add(line.At(0, r));
            for (int c = 0; c < cols; c++)
            {
                var at = new CellRef(row, used.Left + c);
                string shown = s[at] is { IsEmpty: false } ? s.Display(at) : "";
                var t = Ui.Text(shown, size: 9.5, weight: head ? FontWeights.SemiBold : FontWeights.Normal).Also(x => x.Margin = new Thickness(6, 0, 5, 0));
                if (head) t.Foreground = System.Windows.Media.Brushes.White;
                if (!head && s.Value(at) is double) t.HorizontalAlignment = HorizontalAlignment.Right;
                g.Children.Add(t.At(c, r));
            }
        }
        return g;
    }

    private static FrameworkElement WorkbookCard(Workbook w)
    {
        var sp = new StackPanel();
        var preview = new Border { Height = 136, CornerRadius = new CornerRadius(10), ClipToBounds = true, Margin = new Thickness(0, 0, 0, 14), Child = MiniSheet(w) };
        preview.SetResourceReference(Border.BackgroundProperty, "Brush.Canvas");
        sp.Children.Add(preview);

        var top = new DockPanel { Margin = new Thickness(0, 0, 0, 4) };
        top.Children.Add(Ui.Dot(w.Color, 8).Also(x => { x.Margin = new Thickness(0, 0, 8, 0); DockPanel.SetDock(x, Dock.Left); }));
        if (w.Starred) top.Children.Add(Ui.Icon(Ic.Star, 13, "Brush.Amber", filled: true).Also(i => DockPanel.SetDock(i, Dock.Right)));
        top.Children.Add(Ui.Text(w.Template.Length > 0 ? w.Template : "Workbook", muted: true, size: 11.5));
        sp.Children.Add(top);
        sp.Children.Add(Ui.Text(w.Title, size: 14.5, weight: FontWeights.SemiBold));
        sp.Children.Add(Ui.Text(w.FileName, muted: true, size: 11.5).Also(t => t.Margin = new Thickness(0, 2, 0, 10)));
        var foot = new DockPanel();
        foot.Children.Add(Ui.Text(When.Ago(w.LastOpened), muted: true, size: 11.5).Also(t => DockPanel.SetDock(t, Dock.Right)));
        foot.Children.Add(Ui.Text($"{w.SheetsText} · {w.Charts.Length} charts", size: 11.5, brushKey: "Brush.Accent"));
        sp.Children.Add(foot);

        var button = new Button { Style = Ui.S("CardButton"), Content = new Border { Style = Ui.S("Card"), Padding = new Thickness(14, 14, 14, 14), Child = sp }, ToolTip = w.Description };
        button.Click += (_, _) => MainWindow.Instance?.OpenWorkbook(w);
        System.Windows.Automation.AutomationProperties.SetName(button, w.Title);
        return button;
    }

    private static Button Row(string glyph, string glyphBrush, string title, string subtitle, string right, Action click, string? rightBrush = null)
    {
        var b = new Button { Style = Ui.S("BaseButton"), HorizontalContentAlignment = HorizontalAlignment.Stretch, Padding = new Thickness(10, 7, 10, 7), Margin = new Thickness(-10, 0, -10, 0) };
        var row = new DockPanel();
        row.Children.Add(Ui.Icon(glyph, 16, glyphBrush).Also(i => { i.Margin = new Thickness(0, 0, 11, 0); DockPanel.SetDock(i, Dock.Left); }));
        row.Children.Add(Ui.Text(right, muted: rightBrush == null, size: 12, brushKey: rightBrush).Also(x => { x.Margin = new Thickness(10, 0, 0, 0); DockPanel.SetDock(x, Dock.Right); }));
        var texts = new StackPanel();
        texts.Children.Add(Ui.Text(title, size: 13.5));
        texts.Children.Add(Ui.Text(subtitle, muted: true, size: 11.5));
        row.Children.Add(texts);
        b.Content = row;
        b.Click += (_, _) => click();
        System.Windows.Automation.AutomationProperties.SetName(b, title);
        return b;
    }

    private static FrameworkElement RecentSheets()
    {
        var sp = new StackPanel();
        sp.Children.Add(Ui.CardHeader(Ic.History, "Recently edited sheets"));
        foreach (var s in SampleWorkbooks.All.SelectMany(w => w.Sheets).OrderByDescending(s => s.Modified).Take(5))
        {
            var target = s;
            sp.Children.Add(Row(Ic.Sheet, "Brush.Accent", s.Name, $"{s.Workbook.Title} · {s.FormulaCount} formulas", When.Ago(s.Modified), () => MainWindow.Instance?.OpenSheet(target)));
        }
        return Ui.Card(sp);
    }

    private static FrameworkElement ChartsCard()
    {
        var sp = new StackPanel();
        sp.Children.Add(Ui.CardHeader(Ic.ChartColumn, "Charts", null, new Button { Style = Ui.S("LinkButton"), Content = "See all" }
            .Also(b => b.Click += (_, _) => MainWindow.Instance?.GoTo("charts"))));
        foreach (var c in SampleWorkbooks.Recent.SelectMany(w => w.Charts).Take(5))
        {
            var target = c;
            sp.Children.Add(Row(c.Glyph, "Brush.Accent", c.Title, $"{c.Workbook.Title} · {c.KindText}", "", () => MainWindow.Instance?.OpenCharts(target.Workbook)));
        }
        return Ui.Card(sp);
    }

    private static FrameworkElement TemplatesCard()
    {
        var sp = new StackPanel();
        sp.Children.Add(Ui.CardHeader(Ic.Sparkle, "Templates", null, new Button { Style = Ui.S("LinkButton"), Content = "See all" }
            .Also(b => b.Click += (_, _) => MainWindow.Instance?.GoTo("workbooks"))));
        foreach (var (name, glyph, description) in WorkbooksView.Templates.Skip(1).Take(5))
        {
            string feature = $"The {name} template";
            sp.Children.Add(Row(glyph, "Brush.Accent", name, description, "Soon", () => Toaster.Soon(feature)));
        }
        return Ui.Card(sp);
    }
}
