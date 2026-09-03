from __future__ import annotations

import zipfile
import tempfile
import unittest
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook, load_workbook
from pypdf import PdfReader

from payslip.generator import (
    InputValidationError,
    amount_in_words,
    format_currency,
    generate_bulk_payslips,
    load_employee_records,
    safe_filename,
)
from payslip.schema import INPUT_COLUMNS


SAMPLE = {
    "Pay Period": "Jun-26",
    "Employee ID": "EMP-001",
    "Employee Name": "AARAV SHARMA",
    "Date of Birth": "1993-08-17",
    "Gender": "Male",
    "Date of Joining": "2020-06-15",
    "Designation": "Retail Sales Officer",
    "Department": "Sales",
    "Branch Location": "MMK - MANIMAJRA",
    "Bank Name": "First National Bank",
    "Bank Account No.": "001234567890",
    "IFSC Code": "FNBK0000123",
    "PAN / Aadhar ID": "ABCDE1234F / XXXX XXXX 5484",
    "ESI Account No.": "XXXXXX7890",
    "UAN Account No.": "100012345678",
    "Month Days": 30,
    "Full Days": 27,
    "Half Days": 2,
    "Absent Days": 2,
    "Paid Days": 28,
    "DA + Basic Salary Rate": 50000,
    "DA + Basic Salary Earning": 46666.67,
    "Sales Incentive Allowance Rate": 2500,
    "Sales Incentive Allowance Earning": 2500,
    "Others Incentive Allowance Rate": None,
    "Others Incentive Allowance Earning": 750,
    "Performance Bonus Rate": None,
    "Performance Bonus Earning": 1250,
    "Other Allowance Rate": None,
    "Other Allowance Earning": 500,
    "Emp Loan Advance": 0,
    "Provident Fund": 1800,
    "ESIC Insurance": 350,
    "TDS / Professional Tax": 200,
    "Other Deductions": 0,
}


def make_input(path: Path, rows: list[dict[str, object]]) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Employees"
    sheet.append([f"{column}*" if column in {"Pay Period", "Employee ID", "Employee Name"} else column for column in INPUT_COLUMNS])
    for row in rows:
        sheet.append([row.get(column) for column in INPUT_COLUMNS])
    workbook.save(path)
    return path


class PayslipGeneratorTests(unittest.TestCase):
    def setUp(self) -> None:
        self._temporary_directory = tempfile.TemporaryDirectory()
        self.tmp_path = Path(self._temporary_directory.name)

    def tearDown(self) -> None:
        self._temporary_directory.cleanup()

    def test_indian_currency_and_words(self) -> None:
        self.assertEqual(format_currency(Decimal("12345678.90")), "₹ 1,23,45,678.90")
        self.assertEqual(
            amount_in_words(Decimal("48716")),
            "Forty-Eight Thousand Seven Hundred and Sixteen Only",
        )
        self.assertEqual(amount_in_words(Decimal("0.50")), "Zero and Fifty Paise Only")

    def test_load_employee_record_and_totals(self) -> None:
        source = make_input(self.tmp_path / "input.xlsx", [SAMPLE])
        records = load_employee_records(source)
        self.assertEqual(len(records), 1)
        record = records[0]
        self.assertEqual(record.text("Employee ID"), "EMP-001")
        self.assertEqual(record.gross_earnings, Decimal("51666.67"))
        self.assertEqual(record.total_deductions, Decimal("2350.00"))
        self.assertEqual(record.net_pay, Decimal("49316.67"))

    def test_duplicate_employee_period_is_rejected(self) -> None:
        duplicate = dict(SAMPLE)
        duplicate["Employee Name"] = "SECOND NAME"
        source = make_input(self.tmp_path / "duplicates.xlsx", [SAMPLE, duplicate])
        with self.assertRaisesRegex(InputValidationError, r"duplicate Employee ID \+ Pay Period"):
            load_employee_records(source)

    def test_invalid_attendance_is_rejected(self) -> None:
        invalid = dict(SAMPLE)
        invalid["Paid Days"] = 31
        source = make_input(self.tmp_path / "invalid-days.xlsx", [invalid])
        with self.assertRaisesRegex(InputValidationError, r"Paid Days .* exceeds Month Days"):
            load_employee_records(source)

    def test_safe_filename_blocks_path_characters(self) -> None:
        self.assertEqual(safe_filename('Jun/26:EMP*001 "A"'), "Jun_26_EMP_001_A")

    def test_bulk_generation_creates_editable_excel_pdf_and_zip(self) -> None:
        template = Path(__file__).resolve().parents[1] / "templates" / "payslip_output_template.xlsx"
        if not template.exists():
            self.skipTest("Output template is generated during the artifact build step.")
        source = make_input(self.tmp_path / "input.xlsx", [SAMPLE])
        result = generate_bulk_payslips(
            source,
            self.tmp_path / "output",
            output_template=template,
            prefer_excel_pdf=False,
        )
        self.assertEqual(result.generated_count, 1)
        excel_files = list((result.run_directory / "Excel").glob("*.xlsx"))
        pdf_files = list((result.run_directory / "PDF").glob("*.pdf"))
        self.assertEqual(len(excel_files), 1)
        self.assertEqual(len(pdf_files), 1)

        workbook = load_workbook(excel_files[0], data_only=False)
        try:
            sheet = workbook["Payslip"]
            self.assertEqual(sheet["C7"].value, "EMP-001")
            self.assertEqual(sheet["C8"].value, "AARAV SHARMA")
            self.assertEqual(sheet["K22"].value, "=SUM(K17:K21)")
            self.assertEqual(sheet["S22"].value, "=SUM(S17:S21)")
            self.assertEqual(sheet["S24"].value, "=K22-S22")
            self.assertEqual(
                sheet["D26"].value,
                "Forty-Nine Thousand Three Hundred and Sixteen and Sixty-Seven Paise Only",
            )
        finally:
            workbook.close()

        pdf = PdfReader(str(pdf_files[0]))
        self.assertEqual(len(pdf.pages), 1)
        self.assertAlmostEqual(float(pdf.pages[0].mediabox.width), 792.0)
        self.assertAlmostEqual(float(pdf.pages[0].mediabox.height), 612.0)
        extracted = pdf.pages[0].extract_text()
        self.assertIn("AARAV SHARMA", extracted)
        self.assertIn("49,316.67", extracted)

        with zipfile.ZipFile(result.zip_path) as archive:
            members = archive.namelist()
            self.assertTrue(any(name.startswith("Excel/") and name.endswith(".xlsx") for name in members))
            self.assertTrue(any(name.startswith("PDF/") and name.endswith(".pdf") for name in members))
            self.assertIn("generation_manifest.csv", members)


if __name__ == "__main__":
    unittest.main()
