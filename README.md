# Sunaar Bulk Payslip Automation

A small Windows desktop app that turns **one Excel sheet of employee salary rows** into **one editable Excel payslip and one PDF payslip per employee**, plus a ready-to-share ZIP. Everything runs on your own computer; no payroll data leaves the machine.

![Python](https://img.shields.io/badge/Python-3.11%2B-3776AB?logo=python&logoColor=white)
![Tkinter](https://img.shields.io/badge/UI-Tkinter-1F3864)
![openpyxl](https://img.shields.io/badge/Excel-openpyxl-217346?logo=microsoftexcel&logoColor=white)
![ReportLab](https://img.shields.io/badge/PDF-ReportLab-C99A3D)
![Windows](https://img.shields.io/badge/Platform-Windows%2010%2F11-0078D6?logo=windows&logoColor=white)

---

## What problem it solves

Every month the HR / accounts person at Sunaar has to make a payslip for each staff member. Doing that by hand (copying values into a payslip layout, adding totals, writing the amount in words, saving a PDF) is slow and easy to get wrong.

With this app the person:

1. fills **one row per employee** in a bulk Excel template,
2. clicks **Validate & Preview** to catch mistakes,
3. clicks **Generate Excel + PDF**,

and gets every payslip at once, already totalled, with the net pay written in Indian-style words (Lakh / Crore, with Paise), for example *"Forty-Nine Thousand Three Hundred and Sixteen and Sixty-Seven Paise Only"*.

**Who uses it:** the HR / accounts team of a jewellery business, on a normal Windows PC. The on-screen labels are in simple Hinglish (for example *"Excel Template Save Karein"*).

---

## Features

| Feature | What it does |
| --- | --- |
| Bulk input from Excel | Reads `.xlsx` / `.xlsm` files. Looks for a sheet called `Employees`, `Employee Data` or `Data` (otherwise uses the active sheet) and finds the header row automatically in the first 30 rows. |
| Flexible headers | Header names are matched loosely. Trailing `*`, extra spaces and common short forms such as `Emp ID`, `DOB`, `DOJ`, `UAN No`, `Professional Tax` are understood. |
| Validation before anything is written | Stops with a clear list of row-level errors if something is wrong (see [Validation rules](#validation-rules)). |
| Preview table | Shows Row, Pay Period, Employee ID, Name, Gross, Deductions and Net Pay for up to 200 rows before generating. |
| Automatic totals | Gross Earnings, Total Deductions, Net Pay and Amount in words are always recalculated by the app. Grey "preview" columns in the input sheet are ignored. |
| Editable Excel payslip | Copies a branded Excel layout template for each employee and fills the fixed cells. Totals stay as live Excel formulas (`=SUM(K17:K21)`, `=SUM(S17:S21)`, `=K22-S22`). |
| PDF payslip, two ways | **Preferred:** opens one hidden Microsoft Excel session and exports the `Payslip` sheet to PDF, so the PDF matches the workbook exactly. **Fallback:** a built-in ReportLab renderer draws a one-page US Letter landscape payslip if Excel is not available. |
| Indian number format | Money is shown as `₹ 1,23,456.78` style (Indian digit grouping) and the amount in words uses Lakh / Crore. |
| Run report | Writes `generation_manifest.csv` with totals, file names, which PDF backend was used and any warnings, plus `generation_notes.txt` when there were warnings. |
| ZIP for sharing | Zips the whole run folder next to it. |
| Background work | Generation runs on a worker thread so the window stays responsive and a progress bar updates. |
| Error log | If generation crashes in the desktop app, the traceback is saved to `payslip_error.log` in the output folder. |
| Command-line mode | The same engine can be run from a terminal for validation only or for full generation. |
| Local only | No network calls. Internet is needed only once to install Python packages. |

---

## How it works

```mermaid
flowchart LR
    A["Bulk Excel workbook<br/>one row per employee"] --> B["Reader<br/>find sheet and header row"]
    B --> C["Normalise values<br/>numbers, dates, text IDs"]
    C --> D{"Validation<br/>passed?"}
    D -- "No" --> E["Show row-level errors<br/>nothing is written"]
    D -- "Yes" --> F["Copy Excel layout template<br/>fill cells per employee"]
    F --> G{"Microsoft Excel<br/>available?"}
    G -- "Yes" --> H["Hidden Excel session<br/>export Payslip sheet to PDF"]
    G -- "No or failed" --> I["Built-in ReportLab<br/>PDF renderer"]
    H --> J["Run folder<br/>Excel, PDF, manifest"]
    I --> J
    J --> K["ZIP of the run folder"]
```

Step by step:

1. **Pick the input.** In the desktop window (or with `--input` on the command line) you choose a bulk workbook. The app checks that the file exists and is `.xlsx` or `.xlsm`.
2. **Find the data.** `payslip/generator.py` opens the workbook read-only, picks the employee sheet, then scans the first 30 rows to find the row that best matches the known column names in `payslip/schema.py`. The three required columns must be present: `Pay Period`, `Employee ID`, `Employee Name`.
3. **Clean every row.** Money and day columns are turned into exact decimals (a typed `Rs.`, `₹`, commas and spaces are stripped; `(500)` is read as `-500`). Dates of birth / joining are read from Excel dates or common text formats. ID-like columns (Employee ID, bank account, IFSC, PAN / Aadhar, ESI, UAN) are kept as text so leading zeros are not lost. Reading stops after 25 blank rows in a row.
4. **Validate.** Each row is checked (missing required fields, negatives, attendance, dates, duplicates, formulas in input cells). If there is any error, the app shows them all and stops. Soft problems become **warnings** instead, for example negative net pay.
5. **Calculate.** For each employee the app computes Gross Earnings (sum of 5 earning amounts), Total Deductions (sum of 5 deduction amounts), Net Pay, and Net Pay in words. Amounts are rounded half-up to 2 decimals.
6. **Write the Excel payslip.** The output template is copied to `Excel/<PayPeriod>_<EmployeeID>_<Name>_Payslip.xlsx`. Company header text, fixed labels, employee details, attendance, earnings and deductions are written into fixed cells (writing into the top-left cell of merged ranges). Total cells are written as formulas so the file stays editable.
7. **Make the PDF.** If Microsoft Excel and `pywin32` are available, one hidden Excel instance opens each workbook, recalculates it and exports the `Payslip` sheet. If Excel is missing, or a single export fails, the ReportLab renderer draws the same layout directly (navy header, logo, yellow input cells, green totals). The backend used is recorded per row.
8. **Package the run.** A `generation_manifest.csv` (and `generation_notes.txt` if needed) is written, and the run folder is zipped.

### Output layout

```text
<output folder>/
  Payslips_YYYY-MM-DD_HHMMSS/
    Excel/                     editable payslips (.xlsx)
    PDF/                       final payslips (.pdf)
    generation_manifest.csv    totals, file names, PDF backend, warnings
    generation_notes.txt       only when there were warnings
  Payslips_YYYY-MM-DD_HHMMSS.zip
```

If two employees would get the same file name, `_row_<n>` is added to keep them apart. If a run folder with the same timestamp already exists, `_2`, `_3`, ... is added.

---

## Validation rules

Generation stops (no files are created) when any row has:

- a missing `Pay Period`, `Employee ID` or `Employee Name`;
- a value that is not a number in a money or day column (TRUE/FALSE is also rejected);
- a formula (text starting with `=`) in any input column;
- a negative money or day value;
- Full / Half / Absent / Paid Days greater than Month Days;
- Date of Birth on or after Date of Joining;
- the same Employee ID + Pay Period appearing twice;
- no data rows at all, or the same column recognised twice in the header.

These only produce **warnings** (generation continues and the warning goes into the manifest):

- Full Days + half of Half Days is more than Month Days (Paid Days is kept as entered);
- deductions are bigger than earnings, so Net Pay is negative;
- Excel PDF export was not available or failed for a row (the built-in renderer was used).

> The app never prorates salary. There is no rule in the payslip for turning a monthly rate into an earned amount, so you must enter both the **Rate** and the **Earning** values yourself.

---

## Input columns

Defined in `payslip/schema.py`. Only the first three are required; the rest fill the payslip.

| Group | Columns |
| --- | --- |
| Required | `Pay Period`, `Employee ID`, `Employee Name` |
| Employee details | `Date of Birth`, `Gender`, `Date of Joining`, `Designation`, `Department`, `Branch Location`, `Bank Name`, `Bank Account No.`, `IFSC Code`, `PAN / Aadhar ID`, `ESI Account No.`, `UAN Account No.` |
| Attendance | `Month Days`, `Full Days`, `Half Days`, `Absent Days`, `Paid Days` |
| Earnings (Rate + Earning for each) | `DA + Basic Salary`, `Sales Incentive Allowance`, `Others Incentive Allowance`, `Performance Bonus`, `Other Allowance` |
| Deductions | `Emp Loan Advance`, `Provident Fund`, `ESIC Insurance`, `TDS / Professional Tax`, `Other Deductions` |
| Ignored previews | `Gross Earnings`, `Total Deductions`, `Net Pay` (always recalculated) |

Tips: type money as plain numbers (no rupee sign needed), and format ID / account columns as **Text** in Excel so long numbers are not rounded.

### Where values land in the Excel payslip

```text
G1:G4    Company name, address lines, email   (from company config)
Q1       Document title                       (from company config)
S3       Pay Period
C7:C13   Employee ID, Name, DOB, Gender, Bank, Bank Account, IFSC
K7:K13   DOJ, Designation, Department, Branch, PAN/Aadhar, ESI, UAN
S7:S11   Month Days, Full, Half, Absent, Paid Days
I17:I21  Earning rates
K17:K21  Earning amounts
S17:S21  Deduction amounts
K22      Gross Earnings   (=SUM(K17:K21))
S22      Total Deductions (=SUM(S17:S21))
S24      Net Pay          (=K22-S22)
D26      Amount in words
```

If you redesign the template, keep each of these coordinates as the **top-left cell** of its merged range, and keep the sheet named `Payslip`.

---

## Tech stack

| Part | Technology |
| --- | --- |
| Language | Python 3.11+ (launcher tries 3.13, 3.12, 3.11, 3.14, then any Python 3) |
| Desktop UI | Tkinter / ttk |
| Excel read and write | openpyxl |
| PDF fallback renderer | ReportLab (Courier fonts from Windows if present) and Pillow for the logo |
| Excel-to-PDF export | Microsoft Excel through COM (`pywin32`, optional) |
| Tests | `unittest` (also runs under pytest), `pypdf` for reading the generated PDF |
| Packaging | Windows `.bat` launchers that create a private `.venv` |

---

## Run it locally

### Prerequisites

- Windows 10 or 11.
- 64-bit **Python 3.11 or newer** (the `py` launcher or `python` must be on PATH).
- Internet the first time only, to install packages.
- Optional: **Microsoft Excel** for the best-matching PDFs.
- The two Excel templates in a `templates/` folder (see [Good to know](#good-to-know)).

### Easiest way (double-click)

1. Double-click **`Run Payslip Automation.bat`**.
   - On the first run it calls **`Install Dependencies.bat`**, which creates `.venv`, installs `requirements.txt`, and tries to install `pywin32` for Excel PDF export. If `pywin32` fails, the app still works with the built-in PDF renderer.
   - After that it starts the app window with `pythonw` (no console window).
2. Click **Excel Template Save Karein** and save a copy of the bulk template.
3. Replace the sample row with real employee rows (one row = one employee + pay period). Do not rename the headers.
4. Select the filled workbook, choose an output folder (default: `Documents\Sunaar Payslips`), and click **Validate & Preview**.
5. Click **Generate Excel + PDF**, then **Open Last Output**.

### Manual setup (any terminal)

```powershell
py -3.12 -m venv .venv
.venv\Scripts\python.exe -m pip install -r requirements.txt
.venv\Scripts\python.exe -m pip install "pywin32>=306"   # optional, for Excel PDF export
.venv\Scripts\python.exe payslip_app.py                   # opens the desktop window
```

### Command-line mode

```powershell
# Validate only and print one line per employee
.venv\Scripts\python.exe payslip_app.py --input "employees.xlsx" --validate-only

# Generate Excel + PDF + ZIP into a folder
.venv\Scripts\python.exe payslip_app.py --input "employees.xlsx" --output "D:\Payslip Output"

# Skip Microsoft Excel and always use the built-in PDF renderer
.venv\Scripts\python.exe payslip_app.py --input "employees.xlsx" --output "D:\Payslip Output" --built-in-pdf
```

| Option | Meaning |
| --- | --- |
| *(no `--input`)* | Opens the desktop window. |
| `--input` | Bulk employee `.xlsx` / `.xlsm` file. |
| `--output` | Output root folder. Defaults to `Documents\Sunaar Payslips`. |
| `--validate-only` | Validate and print a summary; create no files. |
| `--built-in-pdf` | Do not use Microsoft Excel for PDFs. |

Exit codes: `0` success, `2` validation failed (errors printed), `1` any other failure.

---

## Configuration

There are **no environment variables**. Branding is controlled by files the app looks for next to `payslip_app.py`:

| File | Purpose | Tracked in git? |
| --- | --- | --- |
| `templates/payslip_bulk_upload_template.xlsx` | Blank bulk input sheet that the **Excel Template Save Karein** button copies. | No (`*.xlsx` is ignored) |
| `templates/payslip_output_template.xlsx` | Branded payslip layout with a `Payslip` sheet; copied once per employee. Holds the embedded logo for Excel output. | No (`*.xlsx` is ignored) |
| `config/company.json` | Optional. Overrides header text. Keys: `company_name`, `address_line_1`, `address_line_2`, `email`, `document_title`. Missing keys fall back to built-in defaults. | No (`config/*.json` is ignored; `*.example.json` / `*.template.json` are allowed) |
| `assets/sunaar-logo.jpg` | Logo used by the built-in PDF renderer. | Yes |

To rebrand: edit `config/company.json`, replace the logo inside `templates/payslip_output_template.xlsx`, and also replace `assets/sunaar-logo.jpg` so the fallback PDFs match.

---

## Tests

```powershell
.venv\Scripts\python.exe -m pip install pypdf
.venv\Scripts\python.exe -m unittest discover -s tests -v
```

`tests/test_payslip_generator.py` uses synthetic data and checks:

- Indian currency formatting and amount-in-words;
- reading a record and calculating totals;
- rejecting duplicate Employee ID + Pay Period;
- rejecting impossible attendance;
- safe file names (no path characters);
- a full run (Excel + PDF + ZIP, formulas in place, one landscape Letter page). This test is **skipped** when `templates/payslip_output_template.xlsx` is not present.

---

## Folder map

```text
sunaar-payslip-automation/
  payslip_app.py                 Desktop window (Tkinter) and command-line entry point
  payslip/
    __init__.py                  Public API: load_employee_records, generate_bulk_payslips, errors
    schema.py                    Column names, earning/deduction groups, header aliases
    generator.py                 Excel reading, validation, totals, words, Excel writer,
                                 Excel-COM PDF export, ReportLab PDF renderer, manifest, ZIP
  assets/
    sunaar-logo.jpg              Logo for the built-in PDF renderer
  tests/
    test_payslip_generator.py    Unit and end-to-end tests with synthetic data
  Run Payslip Automation.bat     Starts the app; installs on first run
  Install Dependencies.bat       Finds Python, creates .venv, installs packages (+ optional pywin32)
  requirements.txt               openpyxl, reportlab, Pillow
  package-manifest.json          Short description of the packaged app (version, outputs, backends)
  README_FIRST.txt               One-page Hinglish quick guide for staff
  templates/                     (not in git) the two Excel templates
  config/                        (not in git) optional company.json
```

---

## Good to know

- **The Excel templates are not in this repository.** `.gitignore` excludes all `*.xlsx` files, so you must place `templates/payslip_bulk_upload_template.xlsx` and `templates/payslip_output_template.xlsx` yourself. Without the output template, generation stops with "Payslip output template not found", and the template button shows an error.
- **Payroll output is never committed.** `.gitignore` also excludes `*.pdf`, `*.xls`, `output/`, `outputs/` and `sample_output/`, so generated payslips stay local.
- **Keep the sheet name `Payslip`** in the output template. Excel PDF export and the cell writer both look for it.
- **Excel PDF export needs Windows, Microsoft Excel and `pywin32`.** Any problem there is not fatal; the app switches to the ReportLab renderer and notes it in the manifest.
- **Fonts:** the fallback renderer uses Courier from `C:\Windows\Fonts` when available, otherwise ReportLab's built-in Courier.
- **No proration.** Enter both Rate and Earning for each earning head.
- **Input totals are ignored.** Whatever is typed in the grey Gross / Deductions / Net Pay columns, the app recalculates them.
- **Bundling:** the code supports being frozen with PyInstaller (`sys._MEIPASS` is checked when locating templates, config and logo).
- **Privacy:** all processing is local. The repo intentionally ignores `.env`, key and credential files, company config and generated output.
