using System.Globalization;

namespace GridHawk.Models;

/// <summary>How a number is shown, the common formats from Excel's Number group.</summary>
public enum NumFmt { General, Number, Integer, Decimal1, Currency, Percent, Percent1, Date }

public enum HAlign { Auto, Left, Center, Right }

/// <summary>One cell: what was typed (a value or a formula starting with "=") and how it looks.</summary>
public sealed class Cell
{
    public string Input { get; set; } = "";
    public NumFmt Format { get; set; }
    public bool Bold { get; set; }
    public bool Italic { get; set; }
    public HAlign Align { get; set; }
    /// <summary>Background color (#RRGGBB) or null.</summary>
    public string? Fill { get; set; }
    /// <summary>Text color (#RRGGBB) or null for the theme's text color.</summary>
    public string? Color { get; set; }
    /// <summary>Font size in points; 0 is the default (11 pt).</summary>
    public double Size { get; set; }
    /// <summary>A line along the top of the cell (totals rows).</summary>
    public bool TopBorder { get; set; }

    public bool IsFormula => Input.Length > 1 && Input[0] == '=';
    public bool IsEmpty => Input.Length == 0;

    public string FormatText => Format switch
    {
        NumFmt.Number => "Number",
        NumFmt.Integer => "Number (no decimals)",
        NumFmt.Decimal1 => "Number (1 decimal)",
        NumFmt.Currency => "Currency",
        NumFmt.Percent or NumFmt.Percent1 => "Percentage",
        NumFmt.Date => "Short Date",
        _ => "General",
    };
}

/// <summary>A cell position, 0-based. A1 is (0, 0).</summary>
public readonly record struct CellRef(int Row, int Col)
{
    public string Address => ColName(Col) + (Row + 1).ToString(CultureInfo.InvariantCulture);
    public override string ToString() => Address;

    public static string ColName(int col)
    {
        string s = "";
        for (int c = col + 1; c > 0; c = (c - 1) / 26) s = (char)('A' + (c - 1) % 26) + s;
        return s;
    }

    /// <summary>Parses "B7" or "$B$7" (case-insensitive).</summary>
    public static bool TryParse(string text, out CellRef cell)
    {
        cell = default;
        string s = text.Trim().Replace("$", "").ToUpperInvariant();
        int i = 0, col = 0, row = 0;
        while (i < s.Length && s[i] >= 'A' && s[i] <= 'Z') { col = col * 26 + (s[i] - 'A' + 1); i++; }
        if (i == 0 || i > 3 || i == s.Length) return false;
        int digits = 0;
        while (i < s.Length && char.IsAsciiDigit(s[i])) { row = row * 10 + (s[i] - '0'); i++; digits++; if (digits > 7) return false; }
        if (i != s.Length || row < 1) return false;
        cell = new CellRef(row - 1, col - 1);
        return true;
    }

    public static CellRef Parse(string text) => TryParse(text, out var c) ? c : throw new FormatException($"Not a cell reference: {text}");
}

/// <summary>A rectangle of cells (inclusive corners, any order).</summary>
public readonly record struct CellRange(CellRef A, CellRef B)
{
    public CellRange(CellRef single) : this(single, single) { }

    public int Top => Math.Min(A.Row, B.Row);
    public int Bottom => Math.Max(A.Row, B.Row);
    public int Left => Math.Min(A.Col, B.Col);
    public int Right => Math.Max(A.Col, B.Col);
    public int RowCount => Bottom - Top + 1;
    public int ColCount => Right - Left + 1;
    public int Count => RowCount * ColCount;
    public bool IsSingle => Count == 1;
    public CellRef TopLeft => new(Top, Left);
    public CellRef BottomRight => new(Bottom, Right);

    public bool Contains(CellRef c) => c.Row >= Top && c.Row <= Bottom && c.Col >= Left && c.Col <= Right;

    public IEnumerable<CellRef> Cells
    {
        get
        {
            for (int r = Top; r <= Bottom; r++)
                for (int c = Left; c <= Right; c++)
                    yield return new CellRef(r, c);
        }
    }

    public string Address => IsSingle ? TopLeft.Address : $"{TopLeft.Address}:{BottomRight.Address}";
    public override string ToString() => Address;

    /// <summary>Parses "A1", "A1:C5" or "$A$1:$C$5".</summary>
    public static bool TryParse(string text, out CellRange range)
    {
        range = default;
        var parts = text.Split(':');
        if (parts.Length == 1 && CellRef.TryParse(parts[0], out var one)) { range = new CellRange(one); return true; }
        if (parts.Length == 2 && CellRef.TryParse(parts[0], out var a) && CellRef.TryParse(parts[1], out var b)) { range = new CellRange(a, b); return true; }
        return false;
    }

    public static CellRange Parse(string text) => TryParse(text, out var r) ? r : throw new FormatException($"Not a range: {text}");
}

/// <summary>One worksheet: its cells, column widths and tab color.</summary>
public sealed class Sheet
{
    public const double DefaultColumnWidth = 92, RowHeight = 26;

    public required string Name { get; init; }
    public string TabColor { get; init; } = "";
    public string Description { get; init; } = "";
    public Workbook Workbook { get; internal set; } = null!;
    public DateTime Modified { get; init; } = DateTime.Today;
    /// <summary>Rows and columns that stay put when you scroll (shown with a line; scrolling them is coming soon).</summary>
    public int FrozenRows { get; set; }

    public Dictionary<CellRef, Cell> Cells { get; } = [];
    private readonly Dictionary<int, double> _widths = [];
    private readonly Dictionary<int, double> _heights = [];

    /// <summary>Where the selection was when you last left this sheet.</summary>
    public CellRef Active { get; set; }
    public CellRange Selection { get; set; }

    public Cell? this[CellRef c] => Cells.TryGetValue(c, out var cell) ? cell : null;
    public Cell? this[string address] => this[CellRef.Parse(address)];

    public double Width(int col) => _widths.TryGetValue(col, out var w) ? w : DefaultColumnWidth;
    /// <summary>Row height; rows with bigger text are taller, like Excel's automatic row height.</summary>
    public double Height(int row) => _heights.TryGetValue(row, out var h) ? h : RowHeight;

    /// <summary>The smallest rectangle holding every non-empty cell (A1 when the sheet is empty).</summary>
    public CellRange UsedRange
    {
        get
        {
            var used = Cells.Where(kv => !kv.Value.IsEmpty).Select(kv => kv.Key).ToList();
            if (used.Count == 0) return new CellRange(new CellRef(0, 0));
            return new CellRange(new CellRef(used.Min(c => c.Row), used.Min(c => c.Col)), new CellRef(used.Max(c => c.Row), used.Max(c => c.Col)));
        }
    }

    /// <summary>Rows and columns drawn in the grid: the used range plus room around it (at least 60 rows and 26 columns, A to Z).</summary>
    public int RowCount => Math.Max(60, UsedRange.Bottom + 30);
    public int ColCount => Math.Max(26, UsedRange.Right + 8);

    public int FilledCount => Cells.Values.Count(c => !c.IsEmpty);
    public int FormulaCount => Cells.Values.Count(c => c.IsFormula);

    /// <summary>The value of a cell after formulas are worked out: null, double, string, bool or <see cref="CalcError"/>.</summary>
    public object? Value(CellRef c) => Workbook.Calc.Value(this, c);
    public object? Value(string address) => Value(CellRef.Parse(address));

    /// <summary>The value as shown in the grid, with its number format.</summary>
    public string Display(CellRef c) => Values.Show(Value(c), this[c]?.Format ?? NumFmt.General);
    public string Display(string address) => Display(CellRef.Parse(address));

    // ----- Building sample sheets -----

    private Cell Get(CellRef c)
    {
        if (!Cells.TryGetValue(c, out var cell)) Cells[c] = cell = new Cell();
        return cell;
    }

    private Sheet Each(string range, Action<Cell> action)
    {
        foreach (var c in CellRange.Parse(range).Cells) action(Get(c));
        return this;
    }

    public Sheet Put(string address, string input) { Get(CellRef.Parse(address)).Input = input; return this; }

    /// <summary>Fills cells to the right of <paramref name="start"/>. Null skips a cell.</summary>
    public Sheet Row(string start, params string?[] inputs)
    {
        var s = CellRef.Parse(start);
        for (int i = 0; i < inputs.Length; i++)
            if (inputs[i] is string text) Get(new CellRef(s.Row, s.Col + i)).Input = text;
        return this;
    }

    public Sheet Fmt(string range, NumFmt format) => Each(range, c => c.Format = format);
    public Sheet Bold(string range) => Each(range, c => c.Bold = true);
    public Sheet Italic(string range) => Each(range, c => c.Italic = true);
    public Sheet Align(string range, HAlign align) => Each(range, c => c.Align = align);
    public Sheet Fill(string range, string hex) => Each(range, c => c.Fill = hex);
    public Sheet Color(string range, string hex) => Each(range, c => c.Color = hex);
    public Sheet Size(string range, double points)
    {
        var r = CellRange.Parse(range);
        for (int row = r.Top; row <= r.Bottom; row++) _heights[row] = Math.Max(Height(row), Math.Ceiling(points * 2.3));
        return Each(range, c => c.Size = points);
    }
    public Sheet Total(string range) => Each(range, c => { c.Bold = true; c.TopBorder = true; });

    /// <summary>A header row: bold white text on the given color.</summary>
    public Sheet Header(string range, string hex) => Each(range, c => { c.Bold = true; c.Fill = hex; c.Color = "#FFFFFF"; });

    public Sheet Width(string column, double width)
    {
        _widths[CellRef.Parse(column + "1").Col] = width;
        return this;
    }
}

public enum ChartKind { Column, Bar, Line, Pie, Doughnut }

/// <summary>A chart in a workbook, drawn from ranges of one sheet.</summary>
public sealed class ChartDef
{
    public required string Title { get; init; }
    public required ChartKind Kind { get; init; }
    public required string Sheet { get; init; }
    /// <summary>The labels along the axis (or the pie slices), like "A4:A13".</summary>
    public required string Categories { get; init; }
    /// <summary>Each series: its name and the range with its numbers.</summary>
    public required (string Name, string Range)[] Series { get; init; }
    public string Description { get; init; } = "";
    public NumFmt Format { get; init; } = NumFmt.General;
    public Workbook Workbook { get; internal set; } = null!;

    public Sheet SourceSheet => Workbook.Sheet(Sheet) ?? throw new InvalidOperationException($"{Workbook.Title}: chart '{Title}' uses missing sheet {Sheet}");

    public string KindText => Kind switch
    {
        ChartKind.Column => "Clustered column",
        ChartKind.Bar => "Clustered bar",
        ChartKind.Line => "Line with markers",
        ChartKind.Pie => "Pie",
        _ => "Doughnut",
    };

    public string Glyph => Kind switch
    {
        ChartKind.Column => Ic.ChartColumn,
        ChartKind.Bar => Ic.ChartBar,
        ChartKind.Line => Ic.ChartLine,
        _ => Ic.ChartPie,
    };

    /// <summary>All the cells the chart reads, as one range (for "Show data").</summary>
    public CellRange DataRange
    {
        get
        {
            var all = Series.Select(s => CellRange.Parse(s.Range)).Append(CellRange.Parse(Categories)).ToList();
            return new CellRange(new CellRef(all.Min(r => r.Top), all.Min(r => r.Left)), new CellRef(all.Max(r => r.Bottom), all.Max(r => r.Right)));
        }
    }

    public string SourceText => $"'{Sheet}'!{DataRange.Address}";

    public string[] CategoryLabels() => CellRange.Parse(Categories).Cells.Select(c => SourceSheet.Display(c)).ToArray();

    public double[] SeriesValues(int index) =>
        CellRange.Parse(Series[index].Range).Cells.Select(c => SourceSheet.Value(c) is double d ? d : 0).ToArray();
}

/// <summary>A workbook file: sheets, charts and file details.</summary>
public sealed class Workbook
{
    public required string FileName { get; init; }
    public required string Title { get; init; }
    public string Description { get; init; } = "";
    public string Color { get; init; } = "#17804A";
    public string Folder { get; init; } = "Documents";
    public int SizeKb { get; init; }
    public DateTime Created { get; init; }
    public DateTime Modified { get; init; }
    public DateTime LastOpened { get; init; }
    public bool Starred { get; init; }
    public bool Shared { get; init; }
    public string Template { get; init; } = "";
    public string Author { get; init; } = "";

    private readonly Sheet[] _sheets = [];
    public required Sheet[] Sheets
    {
        get => _sheets;
        init { _sheets = value; foreach (var s in value) s.Workbook = this; }
    }

    private readonly ChartDef[] _charts = [];
    public ChartDef[] Charts
    {
        get => _charts;
        init { _charts = value; foreach (var c in value) c.Workbook = this; }
    }

    private Calc? _calc;
    public Calc Calc => _calc ??= new Calc(this);

    public Sheet First => Sheets[0];
    public Sheet? Sheet(string name) => Sheets.FirstOrDefault(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase));

    public int CellCount => Sheets.Sum(s => s.FilledCount);
    public int FormulaCount => Sheets.Sum(s => s.FormulaCount);
    public string SheetsText => Sheets.Length == 1 ? "1 sheet" : $"{Sheets.Length} sheets";
    public string SizeText => SizeKb >= 1024 ? $"{SizeKb / 1024.0:0.0} MB" : $"{SizeKb} KB";
}

public static class When
{
    public static string Ago(DateTime d)
    {
        var span = DateTime.Now - d;
        if (span.TotalMinutes < 1) return "Just now";
        if (span.TotalMinutes < 60) return $"{(int)span.TotalMinutes} min ago";
        if (d.Date == DateTime.Today) return "Today, " + d.ToString("h:mm tt");
        if (d.Date == DateTime.Today.AddDays(-1)) return "Yesterday, " + d.ToString("h:mm tt");
        if (span.TotalDays < 7) return d.ToString("dddd, h:mm tt");
        return d.Year == DateTime.Today.Year ? d.ToString("MMM d") : d.ToString("MMM d, yyyy");
    }

    public static string Full(DateTime d) => d.ToString("MMMM d, yyyy, h:mm tt");
}
