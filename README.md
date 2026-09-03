# Sunaar Bulk Payslip Automation

This local Windows app converts one bulk employee workbook into:

- one editable Excel payslip (`.xlsx`) per employee/pay period;
- one matching PDF per employee/pay period;
- one ZIP containing all Excel files, PDFs, and a generation manifest.

The payslip layout is reconstructed from `Sunaar_Payslip.pdf`: US Letter landscape, STJ/Sunaar branding, employee and attendance details, five earning heads, five deduction heads, Gross Earnings, Total Deductions, Net Pay, and amount in words.

## Quick start

1. Double-click `Run Payslip Automation.bat`.
2. On the first run, the launcher creates a private Python environment and installs the required packages. Internet is needed only for this first setup.
3. Click **Excel Template Save Karein**.
4. Replace the synthetic sample row with employee data. Keep one employee/pay period per row and do not rename the headers.
5. Select the completed workbook, choose an output folder, and click **Validate & Preview**.
6. Click **Generate Excel + PDF**.

The generated folder contains:

```text
Payslips_YYYY-MM-DD_HHMMSS/
  Excel/                    editable payslips
  PDF/                      final PDFs
  generation_manifest.csv  totals, filenames, backend, warnings
Payslips_YYYY-MM-DD_HHMMSS.zip
```

## Excel input rules

Only these three columns are structurally required for each row:

- `Pay Period*`
- `Employee ID*`
- `Employee Name*`

For a complete payslip, fill the remaining employee, attendance, earning, and deduction columns. Monetary cells must contain numbers without a typed rupee symbol. Keep Employee ID, bank account, IFSC, PAN/Aadhar, ESI, and UAN values as **Text** so Excel does not remove leading zeroes or round long identifiers.

The last three grey columns in the bulk template are previews only. The app independently recalculates:

- Gross Earnings = sum of the five earning amounts;
- Total Deductions = sum of the five deduction amounts;
- Net Pay = Gross Earnings - Total Deductions;
- Amount in words from Net Pay.

The app never auto-prorates salary because the supplied payslip does not define a rate-to-earned rule. Enter both Rate and Earning values explicitly.

## Validation

Generation stops before creating files when it finds missing required fields, invalid numeric inputs, negative attendance or monetary values, duplicate Employee ID + Pay Period pairs, impossible DOB/DOJ ordering, or attendance values greater than Month Days.

The original attached PDF contains example values that do not reconcile (DOB after joining and Paid Days greater than Month Days). Those values were treated only as a visual reference and were not reused in the valid sample row.

## PDF rendering

When Microsoft Excel is installed, the app opens one hidden Excel session, recalculates each generated workbook, and exports the `Payslip` sheet to PDF. This gives the closest match between the editable Excel output and the PDF.

If Excel automation is unavailable, the app automatically uses its built-in one-page PDF renderer and records the fallback in `generation_manifest.csv`.

## Branding changes

- Company text: edit `config/company.json`; the app writes it into the fixed header cells and the built-in PDF renderer.
- Logo: replace the embedded image in `templates/payslip_output_template.xlsx`; also replace `assets/sunaar-logo.jpg` so the built-in PDF fallback uses the same logo.
- Excel layout: edit `templates/payslip_output_template.xlsx` without moving the populated cells documented below.

### Populated output cells

```text
S3       Pay Period
C7:C13   Employee ID, Name, DOB, Gender, Bank, Bank Account, IFSC
K7:K13   DOJ, Designation, Department, Branch, PAN/Aadhar, ESI, UAN
S7:S11   Month, Full, Half, Absent, Paid Days
I17:I21  Earning rates
K17:K21  Earning amounts
S17:S21  Deduction amounts
K22      Gross Earnings formula
S22      Total Deductions formula
S24      Net Pay formula
D26      Amount in words
```

Keep each listed coordinate as the top-left cell of its merged range.

## Command-line mode

After installation:

```powershell
.venv\Scripts\python.exe payslip_app.py --input "employees.xlsx" --output "C:\Payslip Output"
```

Validation only:

```powershell
.venv\Scripts\python.exe payslip_app.py --input "employees.xlsx" --validate-only
```

Use `--built-in-pdf` to skip Microsoft Excel PDF export.

## Privacy

All processing is local. The app does not upload employee or payroll data to any server.
