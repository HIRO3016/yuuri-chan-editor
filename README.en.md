<p align="center"><img src="docs/icon.png" width="120" alt="Yuuri-chan Editor icon"></p>

# Yuuri-chan Editor

[日本語](README.md)

**A Windows editor that lets you work with Python and C# files, and even databases, the way you use Excel.**

![Yuuri-chan Editor features](docs/en-hero.png)

## Why I made this

Many people have used Excel. On the other hand, when it comes to `.py` (Python) or C# files, I found that a surprising number of people, depending on their environment, have never touched development tools such as Visual Studio. And to look at or fix a database (`.db`) file, you usually have to install separate, dedicated software, which makes the first step even harder.

Because everything starts with learning a new tool, even a quick check or a small fix takes time.

So I built **an editor that lets you handle Python and C# files, and even databases, with the Excel skills you already have**. Select a cell, fix it, and press `Ctrl+S` to save. The goal is to keep new things to learn to a minimum, so anyone can start right away.

## Highlights

- **Edit .py and C# files like a spreadsheet**: each line goes into one cell of column A. Fix code the way you fix a cell, then `Ctrl+S` saves it exactly as it was. Python / C# / C / HTML are colored automatically.
- **Use it as a database tool**: open an SQLite `.db`, pick a table, and edit it like Excel. Saving writes only the changed rows to the database.
- **Almost nothing new to learn**: copy and paste, find and replace, AutoFill, formulas, borders and macros all work the way they do in Excel.
- **Light and ready to use**: a single exe of about 370 KB, no installation, starts in about 0.3 s.

## How to use

![Three steps to use it](docs/en-howto.png)

1. Drag & drop a `.py` / `.cs` / `.csv` / `.xlsx` / `.db` file onto the window, or press `Ctrl+O`
2. Edit it the Excel way (double-click or F2 to edit, copy and paste, insert rows, drag the ■ to fill a series)
3. Press `Ctrl+S` to save

Stuck? The blue ? button on the icon bar opens the guide.

## Screens

A sheet with formulas and formatting:

![A sheet with formulas and formatting](docs/en-table.png)

A Python file, colored automatically:

![A Python file opened in Yuuri-chan Editor](docs/en-code.png)

A C file in dark mode:

![A C file in dark mode](docs/en-dark-code.png)

## Download

Download `YuuriChanEditor.zip` from [Releases](../../releases), extract it and double-click `YuuriChanEditor.exe`.

If Windows shows "Windows protected your PC" the first time, choose "More info" → "Run anyway" (this appears for unsigned software made by individuals).

Questions, bug reports and requests are welcome in [Issues](../../issues) (replies may take a while).

## Language

The interface follows the Windows display language (Japanese on Japanese Windows, English otherwise). To switch, choose **View → 言語 / Language** and restart the app.

## Build from source

1. Double-click `build.bat` in the `YuuriChanEditor` folder to create `YuuriChanEditor.exe`.
2. Double-click `YuuriChanEditor.exe` to start it.

You can also drag a file onto the exe or pass it on the command line:

```powershell
.\YuuriChanEditor\YuuriChanEditor.exe .\YuuriChanEditor\sample_en.csv
```

The build uses the C# compiler included with Windows (`%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe`). Visual Studio and the .NET SDK are not required.

## Features

| Area | What it does |
|---|---|
| Sheet | 65,536 rows × 256 columns (A–IV) by default; up to 1,048,576 rows and 1,000 columns in settings |
| Formulas | `=SUM(B2:B10)*1.1`, absolute references like `$A$1`, about 35 functions (`SUM` `AVERAGE` `IF` `ROUND` `VLOOKUP` `COUNTIF` `SUMIF` …) |
| Editing | AutoFill (drag the ■ to continue 1, 2 → 3, 4, 5…, dates, weekdays, numbered text), copy and paste with shifted references, insert / delete rows and columns, sort, find and replace, undo / redo |
| Formatting | Font, font size, font color, fill, bold, italic, underline, borders (all, outline, thick outline, each side) |
| View | Dark mode (black background, monospaced text), show / hide gridlines, zoom 50–300%, character count, sum and average of the selection |
| Macros | Record and run, and write macros much like Excel VBA |
| Code | HTML / Python / C# / C colored automatically; code goes into column A one line per cell and is saved back unchanged |
| Files | CSV / TSV / text (Shift_JIS and UTF-8 detected automatically), save and open Excel workbooks (.xlsx), edit SQLite databases (.db) |

## Editing databases (.db)

Open an SQLite database (`.db` / `.sqlite` / `.sqlite3` / `.db3`) to edit its tables as a sheet. It uses the SQLite built into Windows 10 / 11, so nothing else needs to be installed.

![A database opened in Yuuri-chan Editor](docs/en-db.png)

1. Open a `.db` file (drag & drop works too). If it has two or more tables, choose one from the list
2. It opens as a sheet with the column names in row 1 and the rowid (row number) in column A
3. Edit cells, type into an empty row below, or delete rows
4. Press `Ctrl+S` (or "Save to DB") to write only the changed rows to the database

- Before writing, you confirm the number of updated, added and deleted rows. On the first write, the original file is copied to `filename.bak`.
- All changes are written in one transaction; if anything fails, nothing is changed.
- Empty cells are written as NULL, and formulas as their results. Values such as `00123` stay text in TEXT columns.
- The table picker shows each table's type, row count and columns, plus its first 5 rows. Filter by table or column name.
- After opening, switch tables with "Table:" or "Choose table..." on the icon bar.

![Choosing a table to open](docs/en-db-picker.png)
- Views and tables without a rowid are read-only. Use F12 (Save As) to export them to CSV or Excel.
- Column names in row 1 and rowids in column A cannot be edited directly. Adding or removing columns and creating tables are not supported.
- Sample to try: `YuuriChanEditor/sample.db`

## Speed

| Item | Value |
|---|---|
| Executable size | about 370 KB |
| Time to show a small CSV | about 0.3 s (Excel 2016 on the same PC: 1.64 s) |
| Time to show a 50,000 × 5 CSV with formulas | about 0.7 s (Excel 2016: 1.95 s) |

Measured on one Windows 11 PC by opening the same files. Results vary by environment. With very large data, memory use is similar to Excel.

## Shortcuts

The keys are the same as Excel. See **Help → Keyboard shortcuts** in the app for the full list.

| Key | Action |
|---|---|
| `Ctrl+Arrow` / `Ctrl+Shift+Arrow` | Move to / select to the edge of the data |
| `Ctrl+Space` / `Shift+Space` | Select the whole column / row |
| `F2` / `Ctrl+Enter` | Edit the cell / enter in every selected cell |
| `Ctrl+D` / `Ctrl+R` | Fill down / right |
| `Alt+=` | AutoSum |
| `Ctrl+B` / `Ctrl+I` / `Ctrl+U` | Bold / italic / underline |
| `F3` / `Shift+F3` | Find next / previous |
| `Alt+F8` / `Alt+F11` | Run / edit macros |
| `Ctrl+mouse wheel` | Zoom in / out |

## Macro example

```vb
Sub HighlightLongLines()
    For i = 1 To LastRow(1)
        If Len(Cells(i, 1).Value) > 80 Then
            Cells(i, 1).Interior.Color = RGB(255, 245, 157)
        End If
    Next
    MsgBox "Done"
End Sub
```

Macros are compiled as VB.NET, so not every VBA feature is available (`Worksheets`, `Application` and some others are not supported). Do not run macros from other people without reading them first.

## Files the app creates

| File | Contents |
|---|---|
| `filename.csv.fmt` | Colors, fills, bold, borders, fonts of that CSV, saved next to it |
| `YuuriEditor.macros.vb` | Your macros, next to the exe |
| `YuuriEditor.settings.txt` | Row limit, columns, dark mode, gridlines and language, next to the exe |

## Limitations

- One cell holds one line; selecting across lines, code completion and syntax checking are not available.
- One sheet only. No charts, merged cells or conditional formatting.
- `.xlsx` files: only the first sheet is loaded; charts, pictures, merged cells, conditional formatting and theme colors are not loaded. Old `.xls` files cannot be opened.
- Formats are not stored in the CSV itself, so other programs show the CSV without colors.

## License

[MIT License](LICENSE). Free to use, modify and redistribute (keep the copyright notice and license text). No warranty.

However, **the icon illustration is not covered by the MIT License and may not be reposted, modified or redistributed without permission**. This applies to the character illustration used for the icon (`docs/icon.png`, `YuuriChanEditor/yuuri.ico`, `YuuriChanEditor/yuuri-small.ico`, and the icon inside the images in `docs`). If you redistribute a modified version, replace the icon.

## Trademarks

Microsoft Excel, Visual Studio and Windows are trademarks of Microsoft Corporation. This software is not affiliated with or endorsed by Microsoft.

## Safety

- Macros can run any code. Do not run macros from other people without reading them first.
- Keep a copy of important databases before writing to them (a `.bak` copy is also made automatically before the first write).

## Other

`editor.html` is a separate browser-based text editor (line numbers, ruler, regular-expression search, grep, key macros). Open it on its own to use it.
