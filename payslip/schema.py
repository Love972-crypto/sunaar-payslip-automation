"""Input schema shared by the Excel reader and document generators."""

from __future__ import annotations

import re


REQUIRED_COLUMNS = (
    "Pay Period",
    "Employee ID",
    "Employee Name",
)

INPUT_COLUMNS = (
    "Pay Period",
    "Employee ID",
    "Employee Name",
    "Date of Birth",
    "Gender",
    "Date of Joining",
    "Designation",
    "Department",
    "Branch Location",
    "Bank Name",
    "Bank Account No.",
    "IFSC Code",
    "PAN / Aadhar ID",
    "ESI Account No.",
    "UAN Account No.",
    "Month Days",
    "Full Days",
    "Half Days",
    "Absent Days",
    "Paid Days",
    "DA + Basic Salary Rate",
    "DA + Basic Salary Earning",
    "Sales Incentive Allowance Rate",
    "Sales Incentive Allowance Earning",
    "Others Incentive Allowance Rate",
    "Others Incentive Allowance Earning",
    "Performance Bonus Rate",
    "Performance Bonus Earning",
    "Other Allowance Rate",
    "Other Allowance Earning",
    "Emp Loan Advance",
    "Provident Fund",
    "ESIC Insurance",
    "TDS / Professional Tax",
    "Other Deductions",
)

DERIVED_COLUMNS = (
    "Gross Earnings",
    "Total Deductions",
    "Net Pay",
)

NUMERIC_COLUMNS = (
    "Month Days",
    "Full Days",
    "Half Days",
    "Absent Days",
    "Paid Days",
    "DA + Basic Salary Rate",
    "DA + Basic Salary Earning",
    "Sales Incentive Allowance Rate",
    "Sales Incentive Allowance Earning",
    "Others Incentive Allowance Rate",
    "Others Incentive Allowance Earning",
    "Performance Bonus Rate",
    "Performance Bonus Earning",
    "Other Allowance Rate",
    "Other Allowance Earning",
    "Emp Loan Advance",
    "Provident Fund",
    "ESIC Insurance",
    "TDS / Professional Tax",
    "Other Deductions",
)

EARNING_ROWS = (
    ("DA + Basic Salary", "DA + Basic Salary Rate", "DA + Basic Salary Earning"),
    (
        "Sales Incentive Allowance",
        "Sales Incentive Allowance Rate",
        "Sales Incentive Allowance Earning",
    ),
    (
        "Others Incentive Allowance",
        "Others Incentive Allowance Rate",
        "Others Incentive Allowance Earning",
    ),
    ("Performance Bonus", "Performance Bonus Rate", "Performance Bonus Earning"),
    ("Other Allowance", "Other Allowance Rate", "Other Allowance Earning"),
)

DEDUCTION_ROWS = (
    ("Emp Loan Advance", "Emp Loan Advance"),
    ("Provident Fund", "Provident Fund"),
    ("ESIC Insurance", "ESIC Insurance"),
    ("TDS / Professional Tax", "TDS / Professional Tax"),
    ("Other Deductions", "Other Deductions"),
)


def normalize_header(value: object) -> str:
    """Normalize human-facing headers while keeping symbols meaningful."""

    text = "" if value is None else str(value)
    text = text.replace("\n", " ").replace("\r", " ").strip().lower()
    text = re.sub(r"\s*\*\s*$", "", text)
    text = text.replace("aadhaar", "aadhar")
    text = re.sub(r"\s+", " ", text)
    text = re.sub(r"\s*/\s*", " / ", text)
    text = re.sub(r"\s*\.\s*$", ".", text)
    return text


HEADER_ALIASES: dict[str, str] = {}
for _column in INPUT_COLUMNS + DERIVED_COLUMNS:
    HEADER_ALIASES[normalize_header(_column)] = _column

HEADER_ALIASES.update(
    {
        "salary month": "Pay Period",
        "month": "Pay Period",
        "emp id": "Employee ID",
        "employee code": "Employee ID",
        "emp name": "Employee Name",
        "dob": "Date of Birth",
        "doj": "Date of Joining",
        "bank account": "Bank Account No.",
        "bank a/c no": "Bank Account No.",
        "bank a/c no.": "Bank Account No.",
        "pan / aadhaar id": "PAN / Aadhar ID",
        "pan/aadhar id": "PAN / Aadhar ID",
        "pan/aadhaar id": "PAN / Aadhar ID",
        "esi no": "ESI Account No.",
        "uan no": "UAN Account No.",
        "basic salary rate": "DA + Basic Salary Rate",
        "basic salary earning": "DA + Basic Salary Earning",
        "sales incentive rate": "Sales Incentive Allowance Rate",
        "sales incentive earning": "Sales Incentive Allowance Earning",
        "other incentive rate": "Others Incentive Allowance Rate",
        "other incentive earning": "Others Incentive Allowance Earning",
        "professional tax": "TDS / Professional Tax",
        "tds/professional tax": "TDS / Professional Tax",
    }
)
