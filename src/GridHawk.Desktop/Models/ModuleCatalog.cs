namespace GridHawk.Models;

/// <summary>
/// Every section of GridHawk. Home, Sheets, Charts and Workbooks have their own preview pages; everything else uses
/// the generic ComingSoonView built from this data. Add a module here and it appears in the sidebar automatically.
/// </summary>
public static class ModuleCatalog
{
    public static readonly ModuleInfo Home = new()
    {
        Key = "home", Title = "Home", Glyph = Ic.Home, IsComingSoon = false,
        Tagline = "Recent workbooks, sheets you were working in, charts and templates.",
    };

    public static readonly ModuleInfo Sheets = new()
    {
        Key = "sheets", Title = "Sheets", Glyph = Ic.Grid, IsComingSoon = false,
        Tagline = "The spreadsheet: cells, formulas, the formula bar and sheet tabs.",
    };

    public static readonly ModuleInfo Charts = new()
    {
        Key = "charts", Title = "Charts", Glyph = Ic.ChartColumn, IsComingSoon = false,
        Tagline = "Column, bar, line, pie and doughnut charts drawn from your data.",
    };

    public static readonly ModuleInfo Workbooks = new()
    {
        Key = "workbooks", Title = "Workbooks", Glyph = Ic.FolderOpen, IsComingSoon = false,
        Tagline = "Every workbook you've opened, plus templates to start a new one.",
    };

    public static readonly IReadOnlyList<ModuleInfo> Sidebar =
    [
        Home,
        Sheets,
        Charts,
        Workbooks,
        new()
        {
            Key = "formulas", Title = "Formulas", Glyph = Ic.Function,
            Tagline = "The function library, named ranges and formula checking.",
            Description = "Browse more than 400 functions by category (math, text, date and time, lookup, financial, statistical and logical) with help for every argument. Name cells and ranges so formulas read like sentences, trace which cells a formula depends on, step through a formula with Evaluate Formula, and find errors and circular references before they spread. The sample workbooks already use GridHawk's formula engine.",
            PrimaryAction = "Insert function",
            Kpis = ["Formulas", "Named ranges", "Errors found"],
            Columns = ["Function", "Category", "Used in", "Description"],
            Features =
            [
                "Function library with 400+ functions",
                "Insert Function with help for every argument",
                "XLOOKUP, VLOOKUP, INDEX and MATCH",
                "Dynamic arrays: FILTER, SORT, UNIQUE, SEQUENCE",
                "Date, text, financial and statistical functions",
                "Named ranges and the Name Manager",
                "Trace precedents and dependents",
                "Evaluate Formula, step by step",
                "Error checking and circular references",
                "LAMBDA and LET for your own functions",
            ],
        },
        new()
        {
            Key = "data", Title = "Data", Glyph = Ic.Filter,
            Tagline = "Sort, filter, validate and clean up your data.",
            Description = "Turn a range into a table with banded rows and filter buttons, sort by several columns, filter by values, colors or conditions, and add slicers. Keep data tidy with data validation drop-downs, remove duplicates, split text into columns, Flash Fill patterns, and what-if analysis with Goal Seek, scenarios and data tables.",
            PrimaryAction = "Format as table",
            Kpis = ["Tables", "Filters applied", "Validation rules"],
            Columns = ["Range", "Tool", "Sheet", "Updated"],
            Features =
            [
                "Sort by one or many columns",
                "AutoFilter and advanced filters",
                "Format as table with banded rows",
                "Slicers and timelines",
                "Data validation and drop-down lists",
                "Remove duplicates",
                "Text to columns and Flash Fill",
                "Conditional formatting: data bars, color scales, icons",
                "Goal Seek, scenarios and data tables",
                "Group, outline and subtotals",
            ],
        },
        new()
        {
            Key = "pivot", Title = "PivotTables", Glyph = Ic.Pivot,
            Tagline = "Summarize thousands of rows by dragging fields around.",
            Description = "Pick a table or range and drag fields into Rows, Columns, Values and Filters to total, count and average your data any way you like. Group dates by month or quarter, show values as a percentage of the total, drill down to the rows behind any number, and add a PivotChart that changes along with it.",
            PrimaryAction = "New PivotTable",
            Kpis = ["PivotTables", "PivotCharts", "Data sources"],
            Columns = ["PivotTable", "Source", "Rows", "Values"],
            Features =
            [
                "Drag-and-drop field list",
                "Sum, count, average, min and max",
                "Group dates by month, quarter or year",
                "Show values as % of total or running total",
                "Filters, slicers and timelines",
                "Drill down to the source rows",
                "PivotCharts",
                "Recommended PivotTables",
            ],
        },
        new()
        {
            Key = "review", Title = "Review & share", Glyph = Ic.Comment,
            Tagline = "Comments, notes, spelling, protection and working together.",
            Description = "Leave threaded comments and notes on cells, @mention people, check spelling, and protect sheets or the whole workbook with a password so formulas can't be changed by accident. Share a workbook with family or coworkers, see who's editing, and look back through the version history.",
            PrimaryAction = "New comment",
            Kpis = ["Comments", "Protected sheets", "Shared with"],
            Columns = ["Cell", "Comment", "Author", "When"],
            Features =
            [
                "Threaded comments and @mentions",
                "Cell notes",
                "Spelling check",
                "Protect sheets and workbooks",
                "Allow editing of chosen ranges",
                "Share and edit together",
                "Version history",
                "Accessibility checker",
            ],
        },
        new()
        {
            Key = "external", Title = "Import & export", Glyph = Ic.Import,
            Tagline = "Open Excel files and CSVs, and save to PDF and other formats.",
            Description = "Open and save Microsoft Excel workbooks (.xlsx, .xlsm and older .xls), OpenDocument spreadsheets and CSV or text files with any delimiter. Get data from the web, from JSON and XML, or from DataHawk and other databases, refresh it with one click, and print or save sheets as PDFs that open in PaperHawk.",
            PrimaryAction = "Get data",
            Kpis = ["Connections", "Saved imports", "Last refresh"],
            Columns = ["Source", "Type", "Sheet", "Last refresh"],
            Features =
            [
                "Open and save .xlsx, .xlsm and .xls",
                "OpenDocument .ods",
                "CSV and text files",
                "Get data from the web, JSON and XML",
                "Connect to DataHawk and Access databases",
                "SQL Server, MySQL, PostgreSQL and SQLite",
                "Refreshable queries (Power Query style)",
                "Print, page layout and save as PDF",
            ],
        },
        new()
        {
            Key = "macros", Title = "Macros & scripts", Glyph = Ic.Macro,
            Tagline = "Record macros and automate work with scripts.",
            Description = "Record a macro while you work and play it back with one click or a keyboard shortcut. Edit macros in a VBA-compatible editor, or write modern scripts with code completion, a debugger and buttons on the sheet that run them.",
            PrimaryAction = "Record macro",
            Kpis = ["Macros", "Scripts", "Buttons"],
            Columns = ["Name", "Type", "Shortcut", "Modified"],
            Features =
            [
                "Macro recorder",
                "Run macros from buttons and shortcuts",
                "VBA-compatible editor",
                "Scripts with code completion",
                "Debugger and immediate window",
                "Trusted locations for macro files",
            ],
        },
    ];

    public static readonly ModuleInfo Settings = new()
    {
        Key = "settings", Title = "Settings", Glyph = Ic.Settings,
        Tagline = "Appearance, default font, calculation, file locations and more.",
        Description = "Choose light or dark mode, the default font and size for new workbooks, how many sheets a new workbook has, automatic or manual calculation, AutoSave and AutoRecover, the default file folder, and make GridHawk the default app for .xlsx and .csv files in Windows.",
        PrimaryAction = "Save",
        Columns = ["Setting", "Value"],
        Features =
        [
            "Light, dark or match Windows",
            "Default font and size",
            "Sheets in a new workbook",
            "Automatic or manual calculation",
            "AutoSave and AutoRecover",
            "Default file folder",
            "Make GridHawk the default app for .xlsx and .csv",
            "Keyboard shortcuts",
        ],
    };

    public static IEnumerable<ModuleInfo> All => Sidebar.Append(Settings);

    public static ModuleInfo? Find(string key) => All.FirstOrDefault(m => m.Key == key);
}
