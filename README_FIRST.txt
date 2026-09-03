SUNAAR BULK PAYSLIP AUTOMATION
==============================

OUTPUT: har employee ke liye editable Excel + PDF, saath mein ZIP.

PEHLI BAAR:
1. "Run Payslip Automation.bat" double-click karein.
2. First run par private environment install hoga. Internet required hai.

USE:
1. App mein "Excel Template Save Karein" click karein.
2. Synthetic sample row replace/delete karke employee rows fill karein.
3. Headers rename na karein. IDs/account numbers ko Text format mein rakhein.
4. Excel select karein, output folder choose karein.
5. "Validate & Preview" phir "Generate Excel + PDF" click karein.

OUTPUT FOLDER MEIN:
- Excel\  editable payslips
- PDF\    final PDFs
- generation_manifest.csv
- ek ready ZIP

IMPORTANT:
- Gross, deductions, Net Pay aur amount-in-words app khud calculate karta hai.
- Salary auto-prorate nahi hoti; Rate aur Earning dono explicitly fill karein.
- Microsoft Excel installed ho to PDF same Excel print-layout se export hoti hai.
- Excel na mile to built-in PDF renderer automatic fallback deta hai.
- Saari processing local hai; payroll data internet par upload nahi hota.

Detailed guide: README.md
