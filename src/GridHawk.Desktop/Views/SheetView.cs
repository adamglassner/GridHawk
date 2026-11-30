using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using GridHawk.Models;
using GridHawk.Services;

namespace GridHawk.Views;

/// <summary>
/// The spreadsheet, laid out like Excel: a toolbar, the formula bar (Name Box and the cell's formula), the grid with
/// column letters and row numbers, sheet tabs and a status bar with Sum, Average and Count of the selection and zoom.
/// Working in the preview: selecting cells and ranges (mouse and keyboard), moving between sheets, going to a cell from
/// the Name Box, zoom, gridlines and showing formulas. Typing into cells, formatting and the rest are coming soon.
/// </summary>
public sealed class SheetView : UserControl
{
    public static readonly double[] ZoomSteps = [0.5, 0.75, 0.9, 1.0, 1.1, 1.25, 1.5, 1.75, 2.0];

    public Workbook Workbook { get; private set; }
    public Sheet Sheet { get; private set; }
    public CellRef Active { get; private set; }
    public CellRange Selection { get; private set; }
    public double Zoom => _canvas.Zoom;
    public bool ShowFormulas => _canvas.ShowFormulas;
    public bool ShowGridlines => _canvas.ShowGridlines;

    /// <summary>What the Name Box and the formula bar show (used by the self-test too).</summary>
    public string NameBoxText => _nameBox.Text;
    public string FormulaText => _formula.Text;
    public string StatusText => string.Join("   ", _stats.Children.OfType<TextBlock>().Select(t => t.Text));
    public int SheetTabCount { get; private set; }

    private static MainWindow Main => MainWindow.Instance!;

    private readonly SheetCanvas _canvas;
    private readonly SelectionLayer _selectionLayer;
    private readonly HeaderStrip _colHeader;
    private readonly HeaderStrip _rowHeader;
    private readonly ScrollViewer _body = new() { HorizontalScrollBarVisibility = ScrollBarVisibility.Auto, VerticalScrollBarVisibility = ScrollBarVisibility.Auto, Focusable = false };
    private readonly ScrollViewer _colScroll = new() { HorizontalScrollBarVisibility = ScrollBarVisibility.Hidden, VerticalScrollBarVisibility = ScrollBarVisibility.Disabled, Focusable = false };
    private readonly ScrollViewer _rowScroll = new() { HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled, VerticalScrollBarVisibility = ScrollBarVisibility.Hidden, Focusable = false };
    private readonly Border _corner = new() { BorderThickness = new Thickness(0, 0, 1, 1), Cursor = Cursors.Hand, ToolTip = "Select all (Ctrl+A)" };
    private readonly Grid _gridHost = new();

    private readonly TextBox _nameBox = new() { Width = 104, MinHeight = 30, Padding = new Thickness(6, 3, 6, 3), VerticalContentAlignment = VerticalAlignment.Center, FontWeight = FontWeights.SemiBold };
    private readonly TextBox _formula = new() { MinHeight = 30, Padding = new Thickness(8, 3, 8, 3), VerticalContentAlignment = VerticalAlignment.Center, IsReadOnly = true, FontFamily = new FontFamily("Cascadia Mono, Consolas, Segoe UI") };
    private readonly Button _workbookButton = new() { Style = Ui.S("BaseButton"), Padding = new Thickness(8, 6, 10, 6), Margin = new Thickness(0, 0, 14, 0) };
    private readonly StackPanel _tabs = new() { Orientation = Orientation.Horizontal };
    private readonly StackPanel _stats = new() { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Center };
    private readonly TextBlock _mode = Ui.Text("Ready", muted: true, size: 12);
    private readonly Button _zoomButton = new() { Style = Ui.S("BaseButton"), Padding = new Thickness(8, 2, 8, 2), MinHeight = 26, MinWidth = 54 };
    private readonly Button _formulasButton = new() { Style = Ui.S("BaseButton"), Padding = new Thickness(6), MinHeight = 28, MinWidth = 28, ToolTip = "Show formulas (Ctrl+`)" };
    private readonly Button _gridlinesButton = new() { Style = Ui.S("BaseButton"), Padding = new Thickness(6), MinHeight = 28, MinWidth = 28, ToolTip = "Gridlines" };
    private readonly TextBlock _fontName = Ui.Text("Segoe UI", size: 12.5);
    private readonly TextBlock _fontSize = Ui.Text("11", size: 12.5);
    private readonly TextBlock _formatName = Ui.Text("General", size: 12.5);

    /// <summary>Toolbar buttons that light up when the active cell has that formatting.</summary>
    private readonly List<(Button Button, Func<Cell?, bool> IsOn)> _stateButtons = [];

    private bool _dragging;
    private bool _dragHeaders;
    private bool _dragColumns;

    public SheetView(Sheet sheet, CellRange? select = null)
    {
        Sheet = sheet;
        Workbook = sheet.Workbook;
        Main.SetCurrentWorkbook(Workbook);
        Focusable = true;
        FocusVisualStyle = null;

        _canvas = new SheetCanvas(sheet);
        _selectionLayer = new SelectionLayer(_canvas);
        _colHeader = new HeaderStrip(_canvas, columns: true);
        _rowHeader = new HeaderStrip(_canvas, columns: false);

        var root = new Grid();
        root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        root.RowDefinitions.Add(new RowDefinition());
        root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        root.Children.Add(BuildToolbar().At(0, 0));
        root.Children.Add(BuildFormulaBar().At(0, 1));
        root.Children.Add(BuildGrid().At(0, 2));
        root.Children.Add(BuildTabBar().At(0, 3));
        root.Children.Add(BuildStatusBar().At(0, 4));
        Content = root;

        UpdateWorkbookButton();
        BuildTabs();
        UpdateViewButtons();
        if (select is CellRange r) SelectRange(r, r.TopLeft); else SelectRange(sheet.Selection, sheet.Active);
        Main.RememberSheet(sheet);
        Loaded += (_, _) => { Focus(); ScrollIntoView(Active); };
    }

    // ===== Public actions (also used by the self-test and screenshots) =====

    public void SelectSheet(Sheet sheet)
    {
        if (sheet.Workbook != Workbook) { Main.OpenSheet(sheet); return; }
        SaveSelection();
        Sheet = sheet;
        Main.RememberSheet(sheet);
        _canvas.SetSheet(sheet);
        RefreshLayout();
        BuildTabs();
        SelectRange(sheet.Selection, sheet.Active);
        _body.ScrollToHome();
        ScrollIntoView(Active);
    }

    public void NextSheet(int step)
    {
        int i = Array.IndexOf(Workbook.Sheets, Sheet);
        int j = Math.Clamp(i + step, 0, Workbook.Sheets.Length - 1);
        if (j != i) SelectSheet(Workbook.Sheets[j]);
    }

    public void Select(CellRef cell) => SelectRange(new CellRange(cell), cell);

    /// <summary>Selects a range; <paramref name="active"/> is the cell the formula bar shows (inside the range).</summary>
    public void SelectRange(CellRange range, CellRef? active = null)
    {
        var r = Clamp(range);
        var a = active is CellRef c && r.Contains(Clamp(c)) ? Clamp(c) : r.TopLeft;
        Selection = r;
        Active = a;
        SaveSelection();
        _selectionLayer.Set(Active, Selection);
        bool wholeCols = r.Top == 0 && r.Bottom == _canvas.Rows - 1;
        bool wholeRows = r.Left == 0 && r.Right == _canvas.Cols - 1;
        _colHeader.Set(r, wholeCols);
        _rowHeader.Set(r, wholeRows);
        UpdateFormulaBar();
        UpdateStats();
        UpdateStateButtons();
    }

    /// <summary>Moves the active cell; with <paramref name="extend"/> the selection grows from where it started (Shift+arrow).</summary>
    public void Move(int rows, int cols, bool extend = false)
    {
        if (extend)
        {
            // The far corner of the selection moves; the active cell stays put.
            var anchor = Active;
            var far = new CellRef(Selection.Top == anchor.Row ? Selection.Bottom : Selection.Top, Selection.Left == anchor.Col ? Selection.Right : Selection.Left);
            var moved = Clamp(new CellRef(far.Row + rows, far.Col + cols));
            SelectRange(new CellRange(anchor, moved), anchor);
            ScrollIntoView(moved);
        }
        else
        {
            var to = Clamp(new CellRef(Active.Row + rows, Active.Col + cols));
            Select(to);
            ScrollIntoView(to);
        }
    }

    /// <summary>Goes to a cell or range typed in the Name Box. Returns false if it isn't one.</summary>
    public bool GoToAddress(string text)
    {
        string t = text.Trim();
        int bang = t.LastIndexOf('!');
        if (bang > 0)
        {
            var other = Workbook.Sheet(t[..bang].Trim('\''));
            if (other == null) return false;
            if (other != Sheet) SelectSheet(other);
            t = t[(bang + 1)..];
        }
        if (!CellRange.TryParse(t, out var range)) return false;
        SelectRange(range, range.TopLeft);
        ScrollIntoView(range.TopLeft);
        return true;
    }

    public void SelectAll() => SelectRange(new CellRange(new CellRef(0, 0), new CellRef(_canvas.Rows - 1, _canvas.Cols - 1)), Active);

    public void SelectColumn(int col, bool extend = false)
    {
        int from = extend ? Selection.Left : col;
        if (extend && col < from) from = Selection.Right;
        SelectRange(new CellRange(new CellRef(0, Math.Min(from, col)), new CellRef(_canvas.Rows - 1, Math.Max(from, col))), new CellRef(0, extend ? Active.Col : col));
    }

    public void SelectRow(int row, bool extend = false)
    {
        int from = extend ? Selection.Top : row;
        if (extend && row < from) from = Selection.Bottom;
        SelectRange(new CellRange(new CellRef(Math.Min(from, row), 0), new CellRef(Math.Max(from, row), _canvas.Cols - 1)), new CellRef(extend ? Active.Row : row, 0));
    }

    public void SetZoom(double zoom)
    {
        zoom = Math.Clamp(Math.Round(zoom, 2), ZoomSteps[0], ZoomSteps[^1]);
        if (Math.Abs(zoom - _canvas.Zoom) < 0.001) return;
        _canvas.SetZoom(zoom);
        RefreshLayout();
        _selectionLayer.Set(Active, Selection);
        _zoomButton.Content = $"{zoom * 100:0}%";
        Dispatcher.BeginInvoke(new Action(() => ScrollIntoView(Active)), System.Windows.Threading.DispatcherPriority.Loaded);
    }

    public void ZoomStep(int direction)
    {
        double z = _canvas.Zoom;
        var next = direction > 0 ? ZoomSteps.FirstOrDefault(s => s > z + 0.001, ZoomSteps[^1]) : ZoomSteps.LastOrDefault(s => s < z - 0.001, ZoomSteps[0]);
        SetZoom(next);
    }

    public void SetShowFormulas(bool show)
    {
        _canvas.SetShowFormulas(show);
        _mode.Text = show ? "Showing formulas" : "Ready";
        UpdateViewButtons();
    }

    public void SetGridlines(bool show)
    {
        _canvas.SetGridlines(show);
        UpdateViewButtons();
    }

    // ===== Helpers =====

    private CellRef Clamp(CellRef c) => new(Math.Clamp(c.Row, 0, _canvas.Rows - 1), Math.Clamp(c.Col, 0, _canvas.Cols - 1));
    private CellRange Clamp(CellRange r) => new(Clamp(r.A), Clamp(r.B));

    private void SaveSelection()
    {
        Sheet.Active = Active;
        Sheet.Selection = Selection;
    }

    private void RefreshLayout()
    {
        _selectionLayer.InvalidateMeasure();
        _colHeader.Refresh();
        _rowHeader.Refresh();
        _corner.Width = Math.Round(HeaderStrip.RowHeaderWidth * _canvas.Zoom);
        _corner.Height = Math.Round(HeaderStrip.ColumnHeaderHeight * _canvas.Zoom);
    }

    private void ScrollIntoView(CellRef cell)
    {
        if (!IsLoaded) return;
        var r = _canvas.CellRect(cell);
        double left = _body.HorizontalOffset, top = _body.VerticalOffset;
        double width = _body.ViewportWidth, height = _body.ViewportHeight;
        if (width <= 0 || height <= 0) return;
        if (r.Left < left) _body.ScrollToHorizontalOffset(r.Left);
        else if (r.Right > left + width) _body.ScrollToHorizontalOffset(r.Right - width + 2);
        if (r.Top < top) _body.ScrollToVerticalOffset(r.Top);
        else if (r.Bottom > top + height) _body.ScrollToVerticalOffset(r.Bottom - height + 2);
    }

    private void Soon(string what) => Toaster.Soon(what);

    // ===== Toolbar =====

    private FrameworkElement BuildToolbar()
    {
        var bar = new Border { BorderThickness = new Thickness(0, 0, 0, 1), Padding = new Thickness(16, 10, 16, 10) };
        bar.SetResourceReference(Border.BackgroundProperty, "Brush.Bg");
        bar.SetResourceReference(Border.BorderBrushProperty, "Brush.Border");
        var dock = new DockPanel();

        var right = new StackPanel { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Center };
        right.Children.Add(Tool(Ic.ChartColumn, "Charts in this workbook", () => Main.OpenCharts(Workbook)));
        right.Children.Add(Ui.ToolButton("Printing", Ic.Print, "Print (Ctrl+P)"));
        right.Children.Add(Ui.ToolButton("Sharing workbooks", Ic.Share, "Share"));
        right.Children.Add(Ui.ToolButton("Saving", Ic.Save, "Save (Ctrl+S)"));
        DockPanel.SetDock(right, Dock.Right);
        dock.Children.Add(right);

        _workbookButton.Click += (_, _) => ShowWorkbookMenu();
        System.Windows.Automation.AutomationProperties.SetName(_workbookButton, "Switch workbook");
        DockPanel.SetDock(_workbookButton, Dock.Left);
        dock.Children.Add(_workbookButton);

        var groups = new WrapPanel { VerticalAlignment = VerticalAlignment.Center };

        var history = new StackPanel { Orientation = Orientation.Horizontal };
        history.Children.Add(Ui.ToolButton("Undo", Ic.Undo, "Undo (Ctrl+Z)"));
        history.Children.Add(Ui.ToolButton("Redo", Ic.Redo, "Redo (Ctrl+Y)"));
        history.Children.Add(Ui.ToolButton("Paste", Ic.Paste, "Paste (Ctrl+V)"));
        history.Children.Add(Ui.ToolButton("Copy and paste", Ic.Copy, "Copy (Ctrl+C)"));
        history.Children.Add(Ui.ToolButton("Format Painter", Ic.Brush, "Format Painter"));
        groups.Children.Add(Group(history));

        var font = new StackPanel { Orientation = Orientation.Horizontal };
        font.Children.Add(Picker(_fontName, 112, "Fonts", "Font"));
        font.Children.Add(Picker(_fontSize, 50, "Font sizes", "Font size"));
        font.Children.Add(StateTool(Ic.Bold, "Bold (Ctrl+B)", "Formatting cells", c => c?.Bold == true));
        font.Children.Add(StateTool(Ic.Italic, "Italic (Ctrl+I)", "Formatting cells", c => c?.Italic == true));
        font.Children.Add(Ui.ToolButton("Formatting cells", Ic.Underline, "Underline (Ctrl+U)"));
        font.Children.Add(Ui.ToolButton("Borders", Ic.Borders, "Borders"));
        font.Children.Add(StateTool(Ic.Fill, "Fill color", "Fill colors", c => c?.Fill != null));
        font.Children.Add(Ui.ToolButton("Font colors", Ic.TextColor, "Font color"));
        groups.Children.Add(Group(font));

        var align = new StackPanel { Orientation = Orientation.Horizontal };
        align.Children.Add(StateTool(Ic.AlignLeft, "Align left", "Alignment", c => EffectiveAlign(c) == HAlign.Left));
        align.Children.Add(StateTool(Ic.AlignCenter, "Center", "Alignment", c => EffectiveAlign(c) == HAlign.Center));
        align.Children.Add(StateTool(Ic.AlignRight, "Align right", "Alignment", c => EffectiveAlign(c) == HAlign.Right));
        align.Children.Add(Ui.ToolButton("Wrap text", Ic.Wrap, "Wrap text"));
        align.Children.Add(Ui.ToolButton("Merge & center", Ic.Merge, "Merge & center"));
        groups.Children.Add(Group(align));

        var number = new StackPanel { Orientation = Orientation.Horizontal };
        number.Children.Add(Picker(_formatName, 112, "Number formats", "Number format"));
        number.Children.Add(StateTool(Ic.Currency, "Currency format", "Number formats", c => c?.Format == NumFmt.Currency));
        number.Children.Add(StateTool(Ic.Percent, "Percent style", "Number formats", c => c?.Format is NumFmt.Percent or NumFmt.Percent1));
        number.Children.Add(Ui.ToolButton("Number formats", Ic.DecimalMore, "Increase decimal"));
        number.Children.Add(Ui.ToolButton("Number formats", Ic.DecimalLess, "Decrease decimal"));
        groups.Children.Add(Group(number));

        var cells = new StackPanel { Orientation = Orientation.Horizontal };
        cells.Children.Add(Ui.ToolButton("AutoSum", Ic.AutoSum, "AutoSum (Alt+=)"));
        cells.Children.Add(Ui.ToolButton("Inserting rows and columns", Ic.RowAdd, "Insert rows"));
        cells.Children.Add(Ui.ToolButton("Inserting rows and columns", Ic.ColumnAdd, "Insert columns"));
        cells.Children.Add(Ui.ToolButton("Sorting", Ic.Sort, "Sort"));
        cells.Children.Add(Ui.ToolButton("Filtering", Ic.Filter, "Filter (Ctrl+Shift+L)"));
        cells.Children.Add(Ui.ToolButton("Conditional formatting", Ic.Styles, "Conditional formatting"));
        cells.Children.Add(Ui.ToolButton("Freezing panes", Ic.Freeze, "Freeze panes"));
        cells.Children.Add(Ui.ToolButton("Find and replace", Ic.Search, "Find (Ctrl+F)"));
        groups.Children.Add(cells);

        dock.Children.Add(groups);
        bar.Child = dock;
        return bar;
    }

    /// <summary>How the active cell's contents line up (numbers right, text left, unless the cell says otherwise).</summary>
    private HAlign EffectiveAlign(Cell? c)
    {
        if (c == null || c.IsEmpty) return HAlign.Auto;
        if (c.Align != HAlign.Auto) return c.Align;
        return Sheet.Value(Active) switch { double => HAlign.Right, bool or CalcError => HAlign.Center, _ => HAlign.Left };
    }

    private static FrameworkElement Group(UIElement content)
    {
        var sp = new StackPanel { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Center };
        sp.Children.Add(content);
        sp.Children.Add(Ui.Separator().Also(s => { s.Margin = new Thickness(8, 4, 8, 4); s.Height = 22; }));
        return sp;
    }

    private static Button Tool(string glyph, string tip, Action click)
    {
        var b = new Button { Style = Ui.S("BaseButton"), Padding = new Thickness(7), MinHeight = 32, MinWidth = 32, ToolTip = tip, Content = Ui.Icon(glyph, 15) };
        b.SetResourceReference(ForegroundProperty, "Brush.Text");
        b.Click += (_, _) => click();
        System.Windows.Automation.AutomationProperties.SetName(b, tip);
        return b;
    }

    private Button StateTool(string glyph, string tip, string feature, Func<Cell?, bool> isOn)
    {
        var b = Ui.ToolButton(feature, glyph, tip);
        _stateButtons.Add((b, isOn));
        return b;
    }

    /// <summary>A combo-box-looking button (font, size, number format) that shows the active cell's setting.</summary>
    private static Button Picker(TextBlock label, double width, string feature, string tip)
    {
        var dock = new DockPanel();
        dock.Children.Add(Ui.Icon(Ic.ChevronDown, 10, "Brush.TextMuted").Also(i => { i.Margin = new Thickness(6, 1, 0, 0); DockPanel.SetDock(i, Dock.Right); }));
        dock.Children.Add(label);
        var b = new Button { Style = Ui.S("GhostButton"), Content = dock, Width = width, MinHeight = 30, Padding = new Thickness(9, 3, 8, 3), Margin = new Thickness(0, 0, 4, 0), HorizontalContentAlignment = HorizontalAlignment.Stretch, ToolTip = tip, Tag = feature };
        b.Click += (s, _) => Toaster.Soon(s);
        System.Windows.Automation.AutomationProperties.SetName(b, tip);
        return b;
    }

    private static void SetActive(Button b, bool active)
    {
        b.SetResourceReference(BackgroundProperty, active ? "Brush.AccentSoft" : "Brush.Transparent");
        b.SetResourceReference(ForegroundProperty, active ? "Brush.Accent" : "Brush.Text");
    }

    private void UpdateStateButtons()
    {
        var cell = Sheet[Active];
        foreach (var (button, isOn) in _stateButtons) SetActive(button, isOn(cell));
        _fontName.Text = "Segoe UI";
        _fontSize.Text = (cell is { Size: > 0 } ? cell.Size : 11).ToString("0.#", CultureInfo.InvariantCulture);
        _formatName.Text = cell?.FormatText ?? "General";
    }

    private void UpdateWorkbookButton()
    {
        var row = new StackPanel { Orientation = Orientation.Horizontal };
        row.Children.Add(Ui.Icon(Ic.Workbook, 18, null, filled: true).Also(i => { i.Foreground = Ui.Hex(Workbook.Color); i.Margin = new Thickness(0, 0, 9, 0); }));
        var texts = new StackPanel { VerticalAlignment = VerticalAlignment.Center, MaxWidth = 240 };
        texts.Children.Add(Ui.Text(Workbook.Title, size: 15, weight: FontWeights.Bold).Also(t => t.SetResourceReference(TextBlock.FontFamilyProperty, "DisplayFont")));
        texts.Children.Add(Ui.Text(Workbook.FileName, muted: true, size: 11.5));
        row.Children.Add(texts);
        row.Children.Add(Ui.Icon(Ic.ChevronDown, 12, "Brush.TextMuted").Also(i => i.Margin = new Thickness(10, 2, 0, 0)));
        _workbookButton.Content = row;
        _workbookButton.ToolTip = $"{Workbook.SheetsText} · {Workbook.CellCount} cells · {Workbook.FormulaCount} formulas · {Workbook.SizeText}";
    }

    private void ShowWorkbookMenu()
    {
        var menu = new ContextMenu { PlacementTarget = _workbookButton, Placement = PlacementMode.Bottom };
        foreach (var wb in SampleWorkbooks.Recent)
        {
            var header = new StackPanel { Orientation = Orientation.Horizontal };
            header.Children.Add(Ui.Dot(wb.Color, 10).Also(x => x.Margin = new Thickness(0, 0, 10, 0)));
            header.Children.Add(new TextBlock { Text = wb.Title, FontWeight = wb == Workbook ? FontWeights.SemiBold : FontWeights.Normal });
            var item = new MenuItem { Header = header };
            var target = wb;
            item.Click += (_, _) => { if (target != Workbook) Main.OpenWorkbook(target); };
            menu.Items.Add(item);
        }
        menu.Items.Add(new Separator());
        var open = new MenuItem { Header = "Open a file…" };
        open.Click += (_, _) => Soon("Opening your own Excel and CSV files");
        menu.Items.Add(open);
        menu.IsOpen = true;
    }

    // ===== Formula bar =====

    private FrameworkElement BuildFormulaBar()
    {
        var bar = new Border { BorderThickness = new Thickness(0, 0, 0, 1), Padding = new Thickness(12, 7, 12, 7) };
        bar.SetResourceReference(Border.BackgroundProperty, "Brush.Surface");
        bar.SetResourceReference(Border.BorderBrushProperty, "Brush.Border");
        var dock = new DockPanel();

        _nameBox.ToolTip = "Name Box: type a cell or range (like C12 or A1:D5) and press Enter to go there";
        System.Windows.Automation.AutomationProperties.SetName(_nameBox, "Name Box");
        _nameBox.GotKeyboardFocus += (_, _) => _nameBox.SelectAll();
        _nameBox.KeyDown += (_, e) =>
        {
            if (e.Key == Key.Enter)
            {
                if (!GoToAddress(_nameBox.Text)) { Toaster.Show($"“{_nameBox.Text.Trim()}” isn't a cell or range. Try something like B7 or A1:D5."); UpdateFormulaBar(); }
                Focus();
                e.Handled = true;
            }
            else if (e.Key == Key.Escape) { UpdateFormulaBar(); Focus(); e.Handled = true; }
        };
        DockPanel.SetDock(_nameBox, Dock.Left);
        dock.Children.Add(_nameBox);

        var fx = new Button { Style = Ui.S("BaseButton"), Padding = new Thickness(8, 4, 8, 4), MinHeight = 30, Margin = new Thickness(8, 0, 6, 0), ToolTip = "Insert function", Content = Ui.Icon(Ic.Function, 16, "Brush.Accent") };
        fx.Click += (_, _) => Main.GoTo("formulas");
        System.Windows.Automation.AutomationProperties.SetName(fx, "Insert function");
        DockPanel.SetDock(fx, Dock.Left);
        dock.Children.Add(fx);

        _formula.ToolTip = "The active cell's contents. Editing here is coming soon.";
        System.Windows.Automation.AutomationProperties.SetName(_formula, "Formula bar");
        _formula.PreviewTextInput += (_, e) => { e.Handled = true; Soon("Editing cells"); };
        dock.Children.Add(_formula);
        bar.Child = dock;
        return bar;
    }

    private void UpdateFormulaBar()
    {
        _nameBox.Text = Selection.IsSingle ? Active.Address : Selection.Address;
        var cell = Sheet[Active];
        if (cell == null || cell.IsEmpty) { _formula.Text = ""; return; }
        // Dates show as dates (like Excel); everything else as typed.
        _formula.Text = !cell.IsFormula && cell.Format == NumFmt.Date ? Sheet.Display(Active) : cell.Input;
    }

    // ===== Grid =====

    private FrameworkElement BuildGrid()
    {
        var layers = new Grid();
        layers.Children.Add(_canvas);
        layers.Children.Add(_selectionLayer);
        _selectionLayer.HorizontalAlignment = HorizontalAlignment.Left;
        _selectionLayer.VerticalAlignment = VerticalAlignment.Top;
        _canvas.HorizontalAlignment = HorizontalAlignment.Left;
        _canvas.VerticalAlignment = VerticalAlignment.Top;
        _body.Content = layers;
        _body.SetResourceReference(BackgroundProperty, "Brush.Surface");
        _body.ScrollChanged += (_, e) =>
        {
            _colScroll.ScrollToHorizontalOffset(e.HorizontalOffset);
            _rowScroll.ScrollToVerticalOffset(e.VerticalOffset);
        };

        _colScroll.Content = _colHeader;
        _rowScroll.Content = _rowHeader;
        _colHeader.HorizontalAlignment = HorizontalAlignment.Left;
        _rowHeader.VerticalAlignment = VerticalAlignment.Top;

        _corner.SetResourceReference(Border.BackgroundProperty, "Brush.SurfaceAlt");
        _corner.SetResourceReference(Border.BorderBrushProperty, "Brush.Border");
        _corner.Child = new System.Windows.Shapes.Path
        {
            Data = Geometry.Parse("M 12,0 L 12,12 L 0,12 Z"), Width = 12, Height = 12, Stretch = Stretch.Fill,
            HorizontalAlignment = HorizontalAlignment.Right, VerticalAlignment = VerticalAlignment.Bottom, Margin = new Thickness(0, 0, 4, 4),
        }.Also(p => p.SetResourceReference(System.Windows.Shapes.Shape.FillProperty, "Brush.BarMuted"));
        _corner.MouseLeftButtonDown += (_, e) => { SelectAll(); Focus(); e.Handled = true; };
        System.Windows.Automation.AutomationProperties.SetName(_corner, "Select all");

        _gridHost.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        _gridHost.ColumnDefinitions.Add(new ColumnDefinition());
        _gridHost.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        _gridHost.RowDefinitions.Add(new RowDefinition());
        _gridHost.Children.Add(_corner.At(0, 0));
        _gridHost.Children.Add(_colScroll.At(1, 0));
        _gridHost.Children.Add(_rowScroll.At(0, 1));
        _gridHost.Children.Add(_body.At(1, 1));
        RefreshLayout();

        // Mouse: click, drag and Shift+click on cells and headers
        _canvas.MouseLeftButtonDown += Canvas_MouseDown;
        _canvas.MouseMove += (_, e) => { if (_dragging && !_dragHeaders) ExtendTo(_canvas.HitTest(e.GetPosition(_canvas))); };
        _canvas.MouseLeftButtonUp += (_, _) => EndDrag(_canvas);
        _canvas.MouseRightButtonUp += (_, e) => { var at = _canvas.HitTest(e.GetPosition(_canvas)); if (!Selection.Contains(at)) Select(at); CellMenu().IsOpen = true; e.Handled = true; };
        _body.PreviewMouseWheel += (_, e) =>
        {
            if (Keyboard.Modifiers != ModifierKeys.Control) return;
            ZoomStep(e.Delta > 0 ? 1 : -1);
            e.Handled = true;
        };

        HookHeader(_colHeader, columns: true);
        HookHeader(_rowHeader, columns: false);
        return _gridHost;
    }

    private void Canvas_MouseDown(object sender, MouseButtonEventArgs e)
    {
        Focus();
        var at = _canvas.HitTest(e.GetPosition(_canvas));
        if (e.ClickCount == 2) { Soon("Editing cells"); e.Handled = true; return; }
        if (Keyboard.Modifiers.HasFlag(ModifierKeys.Shift)) SelectRange(new CellRange(Active, at), Active);
        else Select(at);
        _dragging = true;
        _dragHeaders = false;
        _canvas.CaptureMouse();
        e.Handled = true;
    }

    private void ExtendTo(CellRef at) { if (new CellRange(Active, at) != Selection) SelectRange(new CellRange(Active, at), Active); }

    private void EndDrag(UIElement element)
    {
        _dragging = false;
        _dragHeaders = false;
        if (element.IsMouseCaptured) element.ReleaseMouseCapture();
    }

    private void HookHeader(HeaderStrip strip, bool columns)
    {
        strip.Cursor = Cursors.Hand;
        strip.MouseLeftButtonDown += (_, e) =>
        {
            Focus();
            int i = strip.IndexAt(e.GetPosition(strip));
            bool shift = Keyboard.Modifiers.HasFlag(ModifierKeys.Shift);
            if (columns) SelectColumn(i, shift); else SelectRow(i, shift);
            _dragging = true;
            _dragHeaders = true;
            _dragColumns = columns;
            strip.CaptureMouse();
            e.Handled = true;
        };
        strip.MouseMove += (_, e) =>
        {
            if (!_dragging || !_dragHeaders || _dragColumns != columns) return;
            int i = strip.IndexAt(e.GetPosition(strip));
            if (columns) SelectColumn(i, extend: true); else SelectRow(i, extend: true);
        };
        strip.MouseLeftButtonUp += (_, _) => EndDrag(strip);
        strip.MouseRightButtonUp += (_, e) =>
        {
            var menu = new ContextMenu();
            foreach (var label in columns
                ? new[] { "Insert columns", "Delete columns", "Column width…", "Hide", "Unhide" }
                : new[] { "Insert rows", "Delete rows", "Row height…", "Hide", "Unhide" })
            {
                var item = new MenuItem { Header = label };
                string what = label.TrimEnd('…');
                item.Click += (_, _) => Soon(what);
                menu.Items.Add(item);
            }
            menu.IsOpen = true;
            e.Handled = true;
        };
    }

    private ContextMenu CellMenu()
    {
        var menu = new ContextMenu();
        void Add(string header, string feature)
        {
            var item = new MenuItem { Header = header };
            item.Click += (_, _) => Soon(feature);
            menu.Items.Add(item);
        }
        Add("Cut   Ctrl+X", "Cut, copy and paste");
        Add("Copy   Ctrl+C", "Cut, copy and paste");
        Add("Paste   Ctrl+V", "Cut, copy and paste");
        menu.Items.Add(new Separator());
        Add("Insert…", "Inserting cells");
        Add("Delete…", "Deleting cells");
        Add("Clear contents   Delete", "Clearing cells");
        menu.Items.Add(new Separator());
        Add("Sort", "Sorting");
        Add("Filter", "Filtering");
        Add("New comment", "Comments");
        Add("Format cells…   Ctrl+1", "Formatting cells");
        menu.Items.Add(new Separator());
        var chart = new MenuItem { Header = "Charts in this workbook" };
        chart.Click += (_, _) => Main.OpenCharts(Workbook);
        menu.Items.Add(chart);
        return menu;
    }

    // ===== Sheet tabs =====

    private FrameworkElement BuildTabBar()
    {
        var bar = new Border { BorderThickness = new Thickness(0, 1, 0, 0), Padding = new Thickness(8, 0, 12, 0) };
        bar.SetResourceReference(Border.BackgroundProperty, "Brush.Canvas");
        bar.SetResourceReference(Border.BorderBrushProperty, "Brush.Border");
        var dock = new DockPanel();
        var nav = new StackPanel { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(0, 0, 6, 0) };
        nav.Children.Add(Tool(Ic.ChevronLeft, "Previous sheet (Ctrl+Page Up)", () => NextSheet(-1)).Also(b => { b.MinHeight = 28; b.MinWidth = 28; b.Padding = new Thickness(5); }));
        nav.Children.Add(Tool(Ic.ChevronRight, "Next sheet (Ctrl+Page Down)", () => NextSheet(1)).Also(b => { b.MinHeight = 28; b.MinWidth = 28; b.Padding = new Thickness(5); }));
        DockPanel.SetDock(nav, Dock.Left);
        dock.Children.Add(nav);
        dock.Children.Add(new ScrollViewer { HorizontalScrollBarVisibility = ScrollBarVisibility.Auto, VerticalScrollBarVisibility = ScrollBarVisibility.Disabled, Focusable = false, Content = _tabs });
        bar.Child = dock;
        return bar;
    }

    private void BuildTabs()
    {
        _tabs.Children.Clear();
        SheetTabCount = 0;
        foreach (var s in Workbook.Sheets)
        {
            bool active = s == Sheet;
            var label = Ui.Text(s.Name, size: 13, weight: active ? FontWeights.SemiBold : FontWeights.Normal, brushKey: active ? "Brush.Accent" : "Brush.TextMuted");
            var stack = new Grid();
            stack.Children.Add(label.Also(l => l.Margin = new Thickness(14, 0, 14, 0)));
            var stripe = new Border { Height = active ? 3 : 2, VerticalAlignment = VerticalAlignment.Bottom, CornerRadius = new CornerRadius(1.5), Margin = new Thickness(10, 0, 10, 3) };
            if (s.TabColor.Length > 0) stripe.Background = Ui.Hex(s.TabColor);
            else stripe.SetResourceReference(Border.BackgroundProperty, active ? "Brush.Accent" : "Brush.Transparent");
            if (!active) stripe.Opacity = 0.7;
            stack.Children.Add(stripe);
            var tab = new Border
            {
                Height = 34, CornerRadius = new CornerRadius(0, 0, 8, 8), Margin = new Thickness(0, -1, 2, 4), Cursor = Cursors.Hand,
                BorderThickness = new Thickness(1, 0, 1, 1), Child = stack, ToolTip = s.Description.Length > 0 ? s.Description : s.Name,
            };
            tab.SetResourceReference(Border.BackgroundProperty, active ? "Brush.Surface" : "Brush.Transparent");
            tab.SetResourceReference(Border.BorderBrushProperty, active ? "Brush.Border" : "Brush.Transparent");
            var target = s;
            tab.MouseLeftButtonUp += (_, e) => { if (e.ClickCount == 1 && target != Sheet) SelectSheet(target); };
            tab.MouseLeftButtonDown += (_, e) => { if (e.ClickCount == 2) { Soon("Renaming sheets"); e.Handled = true; } };
            tab.MouseRightButtonUp += (_, e) => { TabMenu().IsOpen = true; e.Handled = true; };
            System.Windows.Automation.AutomationProperties.SetName(tab, s.Name);
            _tabs.Children.Add(tab);
            SheetTabCount++;
        }
        var add = new Button { Style = Ui.S("BaseButton"), Padding = new Thickness(7), MinHeight = 28, MinWidth = 28, Margin = new Thickness(6, 0, 0, 4), Content = Ui.Icon(Ic.Add, 13), ToolTip = "New sheet (Shift+F11)", VerticalAlignment = VerticalAlignment.Center };
        add.SetResourceReference(ForegroundProperty, "Brush.TextMuted");
        add.Click += (_, _) => Soon("Adding sheets");
        System.Windows.Automation.AutomationProperties.SetName(add, "New sheet");
        _tabs.Children.Add(add);
    }

    private ContextMenu TabMenu()
    {
        var menu = new ContextMenu();
        foreach (var (label, feature) in new[]
        {
            ("Insert sheet", "Adding sheets"), ("Delete", "Deleting sheets"), ("Rename", "Renaming sheets"), ("Move or copy…", "Moving and copying sheets"),
            ("Tab color", "Tab colors"), ("Protect sheet…", "Protecting sheets"), ("Hide", "Hiding sheets"),
        })
        {
            var item = new MenuItem { Header = label };
            item.Click += (_, _) => Soon(feature);
            menu.Items.Add(item);
        }
        return menu;
    }

    // ===== Status bar =====

    private FrameworkElement BuildStatusBar()
    {
        var bar = new Border { BorderThickness = new Thickness(0, 1, 0, 0), Padding = new Thickness(16, 4, 12, 4) };
        bar.SetResourceReference(Border.BackgroundProperty, "Brush.Bg");
        bar.SetResourceReference(Border.BorderBrushProperty, "Brush.Border");
        var dock = new DockPanel();

        var right = new StackPanel { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Center };
        _gridlinesButton.Content = Ui.Icon(Ic.Grid, 14);
        _gridlinesButton.Click += (_, _) => SetGridlines(!ShowGridlines);
        System.Windows.Automation.AutomationProperties.SetName(_gridlinesButton, "Gridlines");
        _formulasButton.Content = Ui.Icon(Ic.Function, 14);
        _formulasButton.Click += (_, _) => SetShowFormulas(!ShowFormulas);
        System.Windows.Automation.AutomationProperties.SetName(_formulasButton, "Show formulas");
        right.Children.Add(_gridlinesButton);
        right.Children.Add(_formulasButton);
        right.Children.Add(Ui.Separator().Also(s => { s.Height = 18; s.Margin = new Thickness(8, 2, 6, 2); }));
        var minus = Tool(Ic.ZoomOut, "Zoom out (Ctrl+mouse wheel)", () => ZoomStep(-1)).Also(b => { b.MinHeight = 28; b.MinWidth = 28; b.Padding = new Thickness(5); });
        var plus = Tool(Ic.ZoomIn, "Zoom in (Ctrl+mouse wheel)", () => ZoomStep(1)).Also(b => { b.MinHeight = 28; b.MinWidth = 28; b.Padding = new Thickness(5); });
        _zoomButton.Content = "100%";
        _zoomButton.FontSize = 12;
        _zoomButton.ToolTip = "Zoom";
        _zoomButton.Click += (_, _) =>
        {
            var menu = new ContextMenu { PlacementTarget = _zoomButton, Placement = PlacementMode.Top };
            foreach (var z in ZoomSteps)
            {
                var item = new MenuItem { Header = $"{z * 100:0}%", FontWeight = Math.Abs(z - Zoom) < 0.001 ? FontWeights.SemiBold : FontWeights.Normal };
                double target = z;
                item.Click += (_, _) => SetZoom(target);
                menu.Items.Add(item);
            }
            menu.IsOpen = true;
        };
        System.Windows.Automation.AutomationProperties.SetName(_zoomButton, "Zoom");
        right.Children.Add(minus);
        right.Children.Add(_zoomButton);
        right.Children.Add(plus);
        DockPanel.SetDock(right, Dock.Right);
        dock.Children.Add(right);

        DockPanel.SetDock(_stats, Dock.Right);
        _stats.Margin = new Thickness(0, 0, 12, 0);
        dock.Children.Add(_stats);
        dock.Children.Add(_mode);
        bar.Child = dock;
        return bar;
    }

    /// <summary>Average, Count and Sum of the selection, like Excel's status bar (shown when more than one cell is selected).</summary>
    private void UpdateStats()
    {
        _stats.Children.Clear();
        if (Selection.IsSingle) return;
        var used = Sheet.UsedRange;
        // Only look at the part of the selection that has data (whole columns would otherwise be thousands of cells).
        var area = new CellRange(
            new CellRef(Math.Max(Selection.Top, used.Top), Math.Max(Selection.Left, used.Left)),
            new CellRef(Math.Min(Selection.Bottom, used.Bottom), Math.Min(Selection.Right, used.Right)));
        if (area.Top > area.Bottom || area.Left > area.Right) return;
        int count = 0;
        var numbers = new List<double>();
        NumFmt? fmt = null;
        foreach (var c in area.Cells)
        {
            var v = Sheet.Value(c);
            if (v == null) continue;
            count++;
            if (v is double d)
            {
                numbers.Add(d);
                var f = Sheet[c]?.Format ?? NumFmt.General;
                fmt = fmt == null ? f : fmt == f ? fmt : NumFmt.General;
            }
        }
        if (count == 0) return;
        var show = fmt is NumFmt.Percent or NumFmt.Percent1 or NumFmt.Date ? NumFmt.General : fmt ?? NumFmt.General;
        if (show == NumFmt.Integer) show = NumFmt.Number;
        if (numbers.Count > 0)
        {
            Stat($"Average: {Values.Show(numbers.Average(), show == NumFmt.General ? NumFmt.Number : show)}");
            Stat($"Count: {count}");
            Stat($"Sum: {Values.Show(numbers.Sum(), show)}");
        }
        else Stat($"Count: {count}");
    }

    private void Stat(string text) => _stats.Children.Add(Ui.Text(text, size: 12).Also(t => t.Margin = new Thickness(14, 0, 0, 0)));

    private void UpdateViewButtons()
    {
        SetToggle(_formulasButton, ShowFormulas);
        SetToggle(_gridlinesButton, ShowGridlines);
        _formulasButton.ToolTip = ShowFormulas ? "Show values (Ctrl+`)" : "Show formulas (Ctrl+`)";
        _gridlinesButton.ToolTip = ShowGridlines ? "Hide gridlines" : "Show gridlines";
    }

    private static void SetToggle(Button b, bool on)
    {
        b.SetResourceReference(BackgroundProperty, on ? "Brush.AccentSoft" : "Brush.Transparent");
        b.SetResourceReference(ForegroundProperty, on ? "Brush.Accent" : "Brush.TextMuted");
    }

    // ===== Keyboard =====

    protected override void OnPreviewKeyDown(KeyEventArgs e)
    {
        base.OnPreviewKeyDown(e);
        if (e.Handled || e.OriginalSource is TextBox) return;
        bool shift = Keyboard.Modifiers.HasFlag(ModifierKeys.Shift);
        bool ctrl = Keyboard.Modifiers.HasFlag(ModifierKeys.Control);
        var used = Sheet.UsedRange;
        var key = e.Key == Key.System ? e.SystemKey : e.Key;
        bool handled = true;
        switch (key)
        {
            case Key.Up: if (ctrl) Jump(new CellRef(Active.Row > used.Top ? used.Top : 0, Active.Col), shift); else Move(-1, 0, shift); break;
            case Key.Down: if (ctrl) Jump(new CellRef(Active.Row < used.Bottom ? used.Bottom : _canvas.Rows - 1, Active.Col), shift); else Move(1, 0, shift); break;
            case Key.Left: if (ctrl) Jump(new CellRef(Active.Row, Active.Col > used.Left ? used.Left : 0), shift); else Move(0, -1, shift); break;
            case Key.Right: if (ctrl) Jump(new CellRef(Active.Row, Active.Col < used.Right ? used.Right : _canvas.Cols - 1), shift); else Move(0, 1, shift); break;
            case Key.Tab: Move(0, shift ? -1 : 1); break;
            case Key.Enter: Move(shift ? -1 : 1, 0); break;
            case Key.PageDown: if (ctrl) NextSheet(1); else Move(20, 0, shift); break;
            case Key.PageUp: if (ctrl) NextSheet(-1); else Move(-20, 0, shift); break;
            case Key.Home: Jump(ctrl ? new CellRef(0, 0) : new CellRef(Active.Row, 0), shift); break;
            case Key.End when ctrl: Jump(used.BottomRight, shift); break;
            case Key.A when ctrl: SelectAll(); break;
            case Key.Oem3 when ctrl: SetShowFormulas(!ShowFormulas); break; // Ctrl+`
            case Key.OemPlus when ctrl: ZoomStep(1); break;
            case Key.OemMinus when ctrl: ZoomStep(-1); break;
            case Key.F2: Soon("Editing cells"); break;
            case Key.Delete or Key.Back: Soon("Clearing cells"); break;
            case Key.C or Key.X or Key.V when ctrl: Soon("Cut, copy and paste"); break;
            case Key.Z or Key.Y when ctrl: Soon("Undo and redo"); break;
            case Key.B or Key.I or Key.U or Key.D1 when ctrl: Soon("Formatting cells"); break;
            case Key.F or Key.H when ctrl: Soon("Find and replace"); break;
            case Key.G when ctrl: _nameBox.Focus(); break;
            default: handled = false; break;
        }
        if (handled) e.Handled = true;
    }

    private void Jump(CellRef to, bool extend)
    {
        to = Clamp(to);
        if (extend) SelectRange(new CellRange(Active, to), Active); else Select(to);
        ScrollIntoView(to);
    }

    protected override void OnPreviewTextInput(TextCompositionEventArgs e)
    {
        base.OnPreviewTextInput(e);
        if (e.Handled || e.OriginalSource is TextBox || string.IsNullOrWhiteSpace(e.Text) || char.IsControl(e.Text[0])) return;
        if (Keyboard.Modifiers.HasFlag(ModifierKeys.Control)) return;
        Soon("Typing into cells");
        e.Handled = true;
    }
}
