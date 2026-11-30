<p align="center"><img src="assets/gridhawk-256.png" width="128" alt="GridHawk icon"></p>

# GridHawk

A free spreadsheet app for Windows from **Bytehawk Studio**, part of the Hawk suite. It does the job of Microsoft Excel: sheets of cells with formulas, number formats, charts and workbooks. It uses Bytehawk's Hawkline look (the same left sidebar as GuardHawk, LedgerHawk, NoteHawk, PlanHawk, PaperHawk and DataHawk).

> **Preview (0.1.0):** this is the shell. Four sample workbooks open in the spreadsheet with working formulas and charts. Typing into cells, formatting, saving and opening your own Excel files are marked **coming soon**.

## What works in the preview

- **Sheets:** laid out like Excel. Column letters and row numbers, gridlines, sheet tabs (with tab colors) and a formula bar. Numbers line up on the right and text on the left, long text spills into empty cells next to it, and numbers that don't fit show `####`, the way Excel does.
- **Formulas that really work:** every total, average and grade in the samples is worked out by GridHawk's own formula engine: `+ - * / ^ & %`, comparisons, references (`A1`, `$A$1`, `A1:C5`, `Gradebook!H4`, `'Fuel Log'!B2:B15`) and functions like `SUM`, `AVERAGE`, `MIN`, `MAX`, `MEDIAN`, `COUNT`, `COUNTA`, `COUNTIF`, `SUMIF`, `AVERAGEIF`, `IF`, `IFERROR`, `AND`, `OR`, `ROUND`, `ROUNDUP`, `CONCAT`, `LEFT`, `UPPER` and more. Errors show as `#DIV/0!`, `#VALUE!`, `#NAME?` and `#REF!`.
- **Selecting:** click a cell, drag or Shift+click a range, click column letters or row numbers (or drag across them), or the corner to select everything. The keyboard works too: arrows, Shift+arrows, Ctrl+arrows, Tab, Enter, Home, Ctrl+Home, Ctrl+End, Page Up/Down and Ctrl+A.
- **Formula bar and Name Box:** shows the active cell's formula or value. Type a cell or range into the Name Box (like `C12`, `b2:d6` or `'Savings Goals'!A4`) and press Enter to go there (Ctrl+G jumps to it).
- **Status bar:** Average, Count and Sum of the selection, in the cells' number format.
- **View:** zoom from 50% to 200% (buttons, menu or Ctrl+mouse wheel), show formulas instead of values (Ctrl+\`), and hide or show gridlines.
- **Sheet tabs:** switch sheets (also Ctrl+Page Up/Down). Each workbook remembers which sheet and cells you were on.
- **Charts:** column, bar, line, pie and doughnut charts drawn live from the cells, with legends and tooltips. **Show data** jumps to the cells behind a chart.
- **Workbooks:** every sample workbook with filters (opened this week, starred, shared), plus templates.
- **Home:** recent workbooks with a peek at their data, recently edited sheets, charts and templates.
- Light and dark mode (pale cell colors turn into deep tints in dark mode so sheets stay readable).

## Sample workbooks

| Workbook | Sheets | Charts |
|---|---|---|
| Household Budget 2026 | Monthly Budget, Savings Goals, 2026 So Far | 4 |
| Maple Street Books Sales | Q4 Sales, Top Titles | 3 |
| STAT 101 Gradebook | Gradebook, Grade Summary | 2 |
| Fleet Fuel Log | Fuel Log, By Vehicle | 2 |

The people, businesses and numbers are made up.

## Planned

- Type into cells and the formula bar, with AutoComplete for functions; undo and redo
- Open and save Excel `.xlsx`, `.xlsm` and `.xls`, OpenDocument `.ods` and CSV files
- Fonts, colors, borders, merge, wrap, number formats and Format Painter
- Insert and delete rows, columns and sheets; rename, move and color tabs; freeze panes
- 400+ functions including `XLOOKUP`, `VLOOKUP`, `INDEX`/`MATCH` and dynamic arrays
- Sort, filter, tables, conditional formatting, data validation, Flash Fill
- PivotTables and PivotCharts; more chart types (area, scatter, histogram, waterfall, treemap, sparklines)
- Comments, sheet protection, sharing and version history
- Get data from the web, JSON, XML and DataHawk; print and save as PDF
- Macros and scripts

## Run it

- **Installer:** `GridHawk-<version>-Setup.exe` from Releases (or through the Bytehawk Studio Launcher).
- **From source:** install the [.NET 8 SDK](https://dotnet.microsoft.com/download/dotnet/8.0), then double-click `run.bat`.
- **Build the exe, zip and installer:** `.\build.ps1` (needs Inno Setup 6: `winget install JRSoftware.InnoSetup`).

## Project layout

| Path | What |
|---|---|
| `src/GridHawk.Desktop` | WPF (.NET 8) app |
| `src/GridHawk.Desktop/Models/Workbook.cs` | workbooks, sheets, cells, ranges, number formats and charts |
| `src/GridHawk.Desktop/Models/Formula.cs` | the formula engine (parser, functions, errors) and how values are shown |
| `src/GridHawk.Desktop/Models/SampleWorkbooks.cs` | the four sample workbooks |
| `src/GridHawk.Desktop/Models/ModuleCatalog.cs` | every sidebar section and its planned features |
| `src/GridHawk.Desktop/Views/SheetView.cs` | the spreadsheet page (toolbar, formula bar, grid, tabs, status bar) |
| `src/GridHawk.Desktop/Views/SheetCanvas.cs` | draws the cells, selection and headings |
| `src/GridHawk.Desktop/Views/ChartControl.cs` | draws charts |
| `tools/make_icon.py` | draws the app icon |
| `tools/make_icon_font.py` | builds the icon font from Fluent UI System Icons (MIT) |
| `installer/GridHawk.iss` | Inno Setup installer |

Releasing: bump `<Version>` in the .csproj and push to `main`; CI builds, self-tests (formula engine, every page, sheet and chart), test-installs and publishes the GitHub Release.

© 2026 Bytehawk Studio. MIT License.
