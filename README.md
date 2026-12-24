# Local Automated CSV-to-Excel Converter (100% Offline)

A completely local, zero-dependency CSV to Excel (`.xlsx`) converter for Windows.
Your files **never leave your computer** — no uploads, no browser, no cloud, no network requests, and no Python/Node.js installation required.

## Privacy & Safety Guarantees

- **100% offline**: Runs solely on built-in Windows PowerShell 5.1 and .NET (`System.IO.Compression` + OpenXML).
- **Real `.xlsx` output**: Generates standards-compliant OpenXML Excel workbooks directly (not renamed CSVs).
- **Formula-injection safe**: Text starting with `=`, `+`, `-`, or `@` (like `=CMD|...`) is stored as literal text instead of executable Excel formulas.
- **Protects sensitive IDs & phone numbers**: Leading zeros (`00123`, `0987654321`), numbers longer than 15 digits (card/IMEI/tracking/ID numbers), and date strings (`01-02-2026`) are kept as literal text so Excel never silently corrupts or flips them.
- **Never loses originals**: The auto-watcher moves successfully converted CSVs to `processed/` and failed ones to `failed/` (with an `.error.txt` explanation) instead of deleting anything.

## 3 Ways to Use It

### 1. Excel-Style Desktop Studio (Recommended)
Double-click **`Open-Converter-GUI.bat`**.
- Full **Excel-like spreadsheet view** (green Excel header, gridlines, row numbers, alternating rows, cell inspector bar, bottom sheet tabs, and live `Count / Sum / Avg / Min / Max` status bar — zero formulas needed!).
- Drag & drop one or multiple `.csv` files directly onto the grid (or click **Open CSV...** / **Add Folder...**). Each CSV opens as its own **bottom sheet tab**.
- **Click any column header** to sort numeric/currency/date/text data Ascending/Descending.
- **Filter bar & Custom Rule bar**: filter/search a column (or `(Any column)`), set **Top N** rows, or write plain-English rules like `Salary > 1000 AND Department contains Sales`.
- **Right-click any cell** for instant filter (`=`, `!=`, `>`, `<`, `contains`), sort, or copy!
- Click **Export View (`.xlsx`)** to save only the rows you currently see, or **Export All Sheets** to combine every open tab.
- Click **Options...** to configure delimiter, encoding, leading-zero preservation, header styling, freeze top row, AutoFilter, and output folder.
- Toggle **Auto-Watch** to monitor `input/` → `output/` automatically.

### 2. Automated Folder Watcher (Hands-Free)
Double-click **`Start-Auto-Watcher.bat`** and leave the window open (or run it via Windows Task Scheduler).
1. Drop any `.csv` file into `input/`.
2. The watcher waits until copying finishes, converts it to `.xlsx` in `output/`, and moves the original CSV to `processed/`.
3. If a file fails, it is moved to `failed/` with an `.error.txt` file and logged to `logs/converter.log`.

> Tip: For a one-shot scheduled task (e.g., Windows Task Scheduler), run:
> ```powershell
> powershell.exe -NoProfile -ExecutionPolicy Bypass -File "scripts\Watch-CsvFolder.ps1" -RunOnce
> ```

### 3. Drag-and-Drop / Command Line
- **Drag & drop** one or more `.csv` files (or a folder) directly onto **`Convert-CSV-to-Excel.bat`** to create `.xlsx` files right next to them.
- Or double-click **`Convert-CSV-to-Excel.bat`** with no arguments to convert everything inside `input/` into `output/`.
- CLI examples:
  ```powershell
  # Convert a single file
  .\scripts\Convert-CsvToXlsx.ps1 -Paths "C:\path\to\data.csv"

  # Combine multiple CSVs into one multi-sheet Excel workbook
  .\scripts\Convert-CsvToXlsx.ps1 -Paths "C:\path\a.csv","C:\path\b.csv" -Combine -OutputPath "C:\path\report.xlsx"

  # Convert an entire folder recursively, keeping all cells strictly as text
  .\scripts\Convert-CsvToXlsx.ps1 -Paths "C:\path\csvs" -OutputDir "C:\path\excel" -Recurse -KeepAllAsText

  # Force semicolon delimiter and Windows-1252 encoding
  .\scripts\Convert-CsvToXlsx.ps1 -Paths "C:\path\eu.csv" -Delimiter Semicolon -Encoding Windows1252
  ```

## Mac + Windows: `CSV-Studio.html` (single file, works everywhere)

Double-click **`CSV-Studio.html`** (Chrome, Edge, Safari or Firefox on macOS or Windows). Nothing to install, no Python/PowerShell needed. The page blocks all network access, so your CSV never leaves your computer.

It has the same features as the Windows desktop app: Excel-style grid, filter bar, Top N, click-header sorting, a **SQL / Rule** bar (SELECT, WHERE, GROUP BY, HAVING, ORDER BY, LIMIT, aggregates), Clean / Regex (including one-click unwrap of `="05255072"`), multi-file sheet tabs, **Export View (.xlsx)**, **Export All Sheets**, and Export CSV. Leading zeros, long IDs, dates and formula-looking text are always kept as text in the .xlsx.

The PowerShell version in `scripts\` still works on Windows only.

## SQL-Like Filter, Search, Sort & Top N (No Database Needed!)

You can filter, search inside a specific column (or any column), sort rows, and export only the **Top N** rows directly from a CSV — right in the **desktop GUI** (Section 3, complete with a **Preview Filtered Rows...** table window) or via CLI:

```powershell
# Equivalent of: SELECT TOP 100 * FROM employees WHERE Salary > 1000 ORDER BY Salary DESC
.\scripts\Convert-CsvToXlsx.ps1 -Paths "employees.csv" `
  -FilterColumn "Salary" -FilterOp GreaterThan -FilterValue "1000" `
  -SortColumn "Salary" -SortDirection Descending -Top 100

# Search inside a particular column (case-insensitive substring match)
.\scripts\Convert-CsvToXlsx.ps1 -Paths "employees.csv" `
  -FilterColumn "Department" -FilterOp Contains -FilterValue "Engineering"

# Search across ALL columns
.\scripts\Convert-CsvToXlsx.ps1 -Paths "employees.csv" `
  -FilterColumn "*" -FilterOp Contains -FilterValue "Mumbai"

# Filter a numeric or date range
.\scripts\Convert-CsvToXlsx.ps1 -Paths "employees.csv" `
  -FilterColumn "Salary" -FilterOp Between -FilterValue "1000" -FilterValue2 "5000" `
  -SortColumn "Salary" -SortDirection Ascending
```

Supported operators (`-FilterOp`): `Equals`, `NotEquals`, `GreaterThan`, `GreaterOrEqual`, `LessThan`, `LessOrEqual`, `Between`, `Contains`, `NotContains`, `StartsWith`, `EndsWith`, `Regex`, `NotRegex`, `IsEmpty`, `NotEmpty`.
Columns can be referenced by **header name** (e.g. `"Salary"`), **1-based number** (e.g. `"3"`), or **Excel letter** (e.g. `"C"`). Currency symbols (`₹`, `$`, `€`, `£`), thousands commas, and blank cells are handled cleanly when comparing and sorting numbers (blanks always sort to the bottom).

## Run SQL Queries Directly on a CSV (No Database Needed!)

Type a normal SQL query into the **SQL / Rule** bar in the desktop studio (press Enter or **Run Rule**). The grid shows only the result rows/columns, and **Export View (.xlsx)** saves exactly what you see. The table name after `FROM` is ignored (use `data`, `employees`, anything) - the query always runs on the active sheet. Everything runs locally; no code is ever executed (`Invoke-Expression` is not used).

**Supported:** `SELECT` (columns, `*`, `AS` aliases, `DISTINCT`, `TOP n`), `COUNT / SUM / AVG / MIN / MAX`, `UPPER / LOWER / TRIM / LENGTH` (in SELECT), `WHERE` with `AND / OR / NOT / ( )`, `= != <> > >= < <=`, `LIKE / ILIKE` (`%` and `_`), `REGEXP`, `BETWEEN`, `IN (...)`, `IS NULL / IS NOT NULL`, `CONTAINS / STARTS WITH / ENDS WITH`, `GROUP BY`, `HAVING`, `ORDER BY` (multi-column, `ASC/DESC`, may use columns or aggregates not in the SELECT list), `LIMIT n [OFFSET m]`, `-- comments`.

**Notes**
- Column names with spaces: `[First Name]`, `"First Name"` or `` `First Name` ``.
- Currency/percent/number text (`₹3,450`, `$2,100.50`, `(1,200)`) and dates compare numerically/chronologically, while the original cell text is kept in the output.
- Blank cells are treated as NULL: ignored by SUM/AVG/MIN/MAX, sorted last.
- `LIKE` / `=` are case-insensitive unless **Match case** is ticked.
- Not supported: `JOIN`, subqueries, `INSERT/UPDATE/DELETE`, functions inside `WHERE` (use `LIKE`/`ILIKE`/`REGEXP`), multiple statements separated by `;`.

```sql
SELECT TOP 100 * FROM employees WHERE Salary > 1000 ORDER BY Salary DESC
SELECT Department, COUNT(*) AS total, AVG(Salary) AS avg_salary
  FROM employees GROUP BY Department HAVING COUNT(*) > 1 ORDER BY total DESC
SELECT DISTINCT City FROM employees WHERE Salary BETWEEN 1000 AND 5000 AND (City = 'London' OR City = 'Paris')
```

Command line:

```powershell
.\scripts\Convert-CsvToXlsx.ps1 -Paths "employees.csv" -Sql "SELECT TOP 100 * FROM employees WHERE Salary > 1000 ORDER BY Salary DESC"
```

## Clean Columns, Unwrap `="number"`, & Regex Find/Replace

Many CSV exports wrap IDs in `="05255072"` to force Excel to keep leading zeros. You can clean them with **live before/after preview** in the GUI (**Clean / Regex...** button in the ribbon, or right-click any cell → **Unwrap `="..."` in column** / **Clean / Regex Replace**), and always undo with **Restore Original**.

CLI examples:
```powershell
# Unwrap ="05255072" -> 05255072 (leading zeros stay preserved in Excel!)
.\scripts\Convert-CsvToXlsx.ps1 -Paths "export.csv" -CleanColumn "Attendance id" -UnwrapExcelText

# Remove any characters with Regex (empty -CleanReplace removes matches)
.\scripts\Convert-CsvToXlsx.ps1 -Paths "export.csv" -CleanColumn "Attendance id" -CleanMode RegexReplace -CleanPattern '[^0-9]' -CleanReplace ""

# Filter rows with Regex (e.g., IDs starting with 0)
.\scripts\Convert-CsvToXlsx.ps1 -Paths "export.csv" -Where '[Attendance id] regex ^="0'
```

## Folder Structure

| Folder / File | Purpose |
| --- | --- |
| `Open-Converter-GUI.bat` | Launches the native Windows desktop GUI |
| `Start-Auto-Watcher.bat` | Starts the background-friendly folder watcher |
| `Convert-CSV-to-Excel.bat` | Drag-and-drop / quick batch converter |
| `input/` | Drop CSV files here for automatic conversion |
| `output/` | Converted `.xlsx` files appear here |
| `processed/` | Original CSVs moved here after auto-watch succeeds |
| `failed/` | CSVs that failed conversion, paired with `.error.txt` |
| `logs/converter.log` | Timestamped local conversion audit log |
| `scripts/` | Core PowerShell engine, CLI, watcher, and GUI |

## Features Included

- Auto-detects **delimiter**: Comma (`,`), Semicolon (`;`), Tab (`\t`), Pipe (`|`).
- Auto-detects **encoding**: UTF-8, UTF-8 BOM, UTF-16 LE/BE, Windows-1252 / ANSI fallback.
- Full **RFC 4180 CSV parser**: quoted fields, escaped quotes (`""`), embedded commas, and multiline cells.
- Clean **Excel formatting**: styled navy bold header row, frozen top row, AutoFilter enabled, auto-fitted column widths, wrapped multiline cells.
- **Collision protection**: auto-watcher appends `(1)`, `(2)`, etc. instead of silently overwriting an existing `.xlsx`.
- **Safe atomic writes**: writes to a temporary file first and moves into place only after the workbook is complete.
- **Excel limits enforced**: validates against Excel's 1,048,576 rows x 16,384 columns limit per sheet.
