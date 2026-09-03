"""Bulk Excel-to-payslip automation.

The editable output is an XLSX copied from the supplied Sunaar layout template.
PDF export prefers Microsoft Excel itself so the PDF matches the workbook's
print layout.  A ReportLab renderer is included as an offline fallback.
"""

from __future__ import annotations

import csv
import json
import math
import re
import shutil
import sys
import zipfile
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any, Callable, Iterable, Mapping

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.utils.datetime import from_excel
from reportlab.lib.colors import HexColor, white
from reportlab.lib.pagesizes import landscape, letter
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas

from .schema import (
    DEDUCTION_ROWS,
    DERIVED_COLUMNS,
    EARNING_ROWS,
    HEADER_ALIASES,
    INPUT_COLUMNS,
    NUMERIC_COLUMNS,
    REQUIRED_COLUMNS,
    normalize_header,
)


MONEY_QUANTUM = Decimal("0.01")
DAY_COLUMNS = {"Month Days", "Full Days", "Half Days", "Absent Days", "Paid Days"}
DATE_COLUMNS = {"Date of Birth", "Date of Joining"}
TEXT_ID_COLUMNS = {
    "Employee ID",
    "Bank Account No.",
    "IFSC Code",
    "PAN / Aadhar ID",
    "ESI Account No.",
    "UAN Account No.",
}


class InputValidationError(ValueError):
    """Raised when the bulk upload cannot be safely generated."""

    def __init__(self, errors: Iterable[str]):
        self.errors = list(errors)
        super().__init__("\n".join(self.errors))


@dataclass
class EmployeeRecord:
    source_row: int
    data: dict[str, Any]
    warnings: list[str] = field(default_factory=list)

    def text(self, key: str) -> str:
        return display_text(self.data.get(key), key)

    def number(self, key: str) -> Decimal:
        value = self.data.get(key)
        return value if isinstance(value, Decimal) else Decimal("0")

    @property
    def gross_earnings(self) -> Decimal:
        return money(sum((self.number(amount_key) for _, _, amount_key in EARNING_ROWS), Decimal("0")))

    @property
    def total_deductions(self) -> Decimal:
        return money(sum((self.number(amount_key) for _, amount_key in DEDUCTION_ROWS), Decimal("0")))

    @property
    def net_pay(self) -> Decimal:
        return money(self.gross_earnings - self.total_deductions)


@dataclass(frozen=True)
class BulkGenerationResult:
    run_directory: Path
    zip_path: Path
    generated_count: int
    warnings: tuple[str, ...]
    pdf_backends: tuple[str, ...]


ProgressCallback = Callable[[int, int, str], None]


def _application_root() -> Path:
    bundled_root = getattr(sys, "_MEIPASS", None)
    if bundled_root:
        return Path(bundled_root)
    return Path(__file__).resolve().parents[1]


def default_bulk_template_path() -> Path:
    return _application_root() / "templates" / "payslip_bulk_upload_template.xlsx"


def default_output_template_path() -> Path:
    return _application_root() / "templates" / "payslip_output_template.xlsx"


def default_logo_path() -> Path:
    return _application_root() / "assets" / "sunaar-logo.jpg"


def default_company_config_path() -> Path:
    return _application_root() / "config" / "company.json"


def load_company_config(path: Path | None = None) -> dict[str, str]:
    config_path = path or default_company_config_path()
    defaults = {
        "company_name": "STJ JEWELS LIMITED",
        "address_line_1": "Unit no.303-304N, Mohali Citi Centre 3, AEROCITY ROAD",
        "address_line_2": "Mohali, COMMERCIAL BLOCK F MOHALI, SAS Nagar, Punjab-140306",
        "email": "hr.sunaar@thestjgroup.com",
        "document_title": "PAYSLIP",
    }
    if config_path.exists():
        loaded = json.loads(config_path.read_text(encoding="utf-8"))
        defaults.update({key: str(value) for key, value in loaded.items() if value is not None})
    return defaults


def is_blank(value: Any) -> bool:
    return value is None or (isinstance(value, str) and not value.strip())


def display_text(value: Any, column: str = "") -> str:
    if is_blank(value):
        return ""
    if isinstance(value, datetime):
        value = value.date()
    if isinstance(value, date):
        if column == "Date of Joining":
            return value.strftime("%d %B %Y")
        if column == "Pay Period":
            return value.strftime("%b-%y")
        return value.isoformat()
    if isinstance(value, Decimal):
        if column in DAY_COLUMNS:
            return decimal_plain(value)
        return str(value)
    if isinstance(value, float) and math.isfinite(value) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def decimal_plain(value: Decimal) -> str:
    if value == value.to_integral_value():
        return str(int(value))
    return format(value.normalize(), "f")


def parse_decimal(value: Any, column: str, row_number: int) -> Decimal | None:
    if is_blank(value):
        return None
    if isinstance(value, bool):
        raise InputValidationError([f"Row {row_number}: {column} must be a number, not TRUE/FALSE."])
    if isinstance(value, Decimal):
        parsed = value
    elif isinstance(value, (int, float)):
        if isinstance(value, float) and not math.isfinite(value):
            raise InputValidationError([f"Row {row_number}: {column} is not a finite number."])
        parsed = Decimal(str(value))
    else:
        text = str(value).strip()
        if text.startswith("="):
            raise InputValidationError(
                [f"Row {row_number}: formulas are not allowed in input column '{column}'. Enter a value."]
            )
        negative = text.startswith("(") and text.endswith(")")
        cleaned = re.sub(r"(?i)rs\.?", "", text)
        cleaned = cleaned.replace("₹", "").replace(",", "").replace(" ", "")
        if negative:
            cleaned = f"-{cleaned[1:-1]}"
        try:
            parsed = Decimal(cleaned)
        except InvalidOperation as exc:
            raise InputValidationError(
                [f"Row {row_number}: '{value}' is not a valid number for {column}."]
            ) from exc
    if not parsed.is_finite():
        raise InputValidationError([f"Row {row_number}: {column} is not a finite number."])
    return parsed


def money(value: Decimal | int | float | str) -> Decimal:
    parsed = value if isinstance(value, Decimal) else Decimal(str(value))
    return parsed.quantize(MONEY_QUANTUM, rounding=ROUND_HALF_UP)


def _select_employee_sheet(workbook: Any) -> Any:
    for sheet_name in workbook.sheetnames:
        if sheet_name.strip().lower() in {"employees", "employee data", "data"}:
            return workbook[sheet_name]
    return workbook.active


def _find_header_row(sheet: Any) -> tuple[int, dict[int, str]]:
    best: tuple[int, dict[int, str]] | None = None
    best_score = -1
    max_column = min(max(sheet.max_column or 100, 1), 100)
    max_row = min(max(sheet.max_row or 30, 1), 30)
    for row_number in range(1, max_row + 1):
        column_map: dict[int, str] = {}
        for column_number in range(1, max_column + 1):
            raw = sheet.cell(row_number, column_number).value
            canonical = HEADER_ALIASES.get(normalize_header(raw))
            if canonical:
                column_map[column_number] = canonical
        score = len(set(column_map.values()))
        if score > best_score:
            best = (row_number, column_map)
            best_score = score
        if all(required in column_map.values() for required in REQUIRED_COLUMNS) and score >= 8:
            return row_number, column_map
    if best and all(required in best[1].values() for required in REQUIRED_COLUMNS):
        return best
    found = sorted(set(best[1].values())) if best else []
    raise InputValidationError(
        [
            "Could not find the Employees header row.",
            f"Required columns: {', '.join(REQUIRED_COLUMNS)}.",
            f"Recognized near the best row: {', '.join(found) if found else 'none'}.",
        ]
    )


def _coerce_date(value: Any) -> Any:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date) or is_blank(value):
        return value
    if isinstance(value, (int, float)):
        try:
            converted = from_excel(value)
            return converted.date() if isinstance(converted, datetime) else converted
        except Exception:
            return value
    text = str(value).strip()
    for fmt in (
        "%Y-%m-%d",
        "%d-%m-%Y",
        "%d/%m/%Y",
        "%d %B %Y",
        "%d %b %Y",
        "%m/%d/%Y",
    ):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return value


def _validate_record(record: EmployeeRecord) -> list[str]:
    errors: list[str] = []
    row = record.source_row
    for required in REQUIRED_COLUMNS:
        if is_blank(record.data.get(required)):
            errors.append(f"Row {row}: {required} is required.")

    for column in NUMERIC_COLUMNS:
        value = record.data.get(column)
        if value is not None and value < 0:
            errors.append(f"Row {row}: {column} cannot be negative.")

    month_days = record.number("Month Days")
    if month_days > 0:
        for day_column in ("Full Days", "Half Days", "Absent Days", "Paid Days"):
            day_value = record.data.get(day_column)
            if isinstance(day_value, Decimal) and day_value > month_days:
                errors.append(
                    f"Row {row}: {day_column} ({decimal_plain(day_value)}) exceeds Month Days "
                    f"({decimal_plain(month_days)})."
                )
        weighted_days = record.number("Full Days") + record.number("Half Days") * Decimal("0.5")
        if weighted_days > month_days:
            record.warnings.append(
                f"Row {row}: Full Days + half of Half Days exceeds Month Days; Paid Days was kept as entered."
            )

    dob = record.data.get("Date of Birth")
    doj = record.data.get("Date of Joining")
    if isinstance(dob, date) and isinstance(doj, date) and dob >= doj:
        errors.append(f"Row {row}: Date of Birth must be earlier than Date of Joining.")

    if record.net_pay < 0:
        record.warnings.append(f"Row {row}: deductions exceed earnings, so Net Pay is negative.")

    return errors


def load_employee_records(workbook_path: str | Path) -> list[EmployeeRecord]:
    """Read, normalize and validate one row per employee/pay period."""

    source = Path(workbook_path)
    if not source.exists():
        raise InputValidationError([f"Excel file not found: {source}"])
    if source.suffix.lower() not in {".xlsx", ".xlsm"}:
        raise InputValidationError(["Please upload an .xlsx or .xlsm file."])

    workbook = load_workbook(source, read_only=True, data_only=False)
    try:
        sheet = _select_employee_sheet(workbook)
        header_row, column_map = _find_header_row(sheet)
        duplicates = [
            canonical
            for canonical in set(column_map.values())
            if list(column_map.values()).count(canonical) > 1
        ]
        if duplicates:
            raise InputValidationError(
                [f"Duplicate recognized columns in the header: {', '.join(sorted(duplicates))}."]
            )

        records: list[EmployeeRecord] = []
        errors: list[str] = []
        seen_keys: dict[tuple[str, str], int] = {}
        blank_streak = 0

        final_row = sheet.max_row or (header_row + 10_000)
        for row_number in range(header_row + 1, final_row + 1):
            raw_data = {
                canonical: sheet.cell(row_number, column_number).value
                for column_number, canonical in column_map.items()
                if canonical in INPUT_COLUMNS
            }
            if all(is_blank(value) for value in raw_data.values()):
                blank_streak += 1
                if blank_streak >= 25:
                    break
                continue
            blank_streak = 0

            normalized: dict[str, Any] = {column: None for column in INPUT_COLUMNS}
            normalized.update(raw_data)

            for column in INPUT_COLUMNS:
                value = normalized.get(column)
                if isinstance(value, str) and value.startswith("="):
                    errors.append(
                        f"Row {row_number}: formulas are not allowed in input column '{column}'. Enter a value."
                    )
                    normalized[column] = None

            for column in NUMERIC_COLUMNS:
                try:
                    normalized[column] = parse_decimal(normalized.get(column), column, row_number)
                except InputValidationError as exc:
                    errors.extend(exc.errors)
                    normalized[column] = None

            for column in DATE_COLUMNS:
                normalized[column] = _coerce_date(normalized.get(column))

            for column in TEXT_ID_COLUMNS:
                value = normalized.get(column)
                if isinstance(value, float) and value.is_integer():
                    normalized[column] = str(int(value))
                elif isinstance(value, int):
                    normalized[column] = str(value)

            record = EmployeeRecord(source_row=row_number, data=normalized)
            errors.extend(_validate_record(record))

            duplicate_key = (
                normalize_header(record.text("Pay Period")),
                normalize_header(record.text("Employee ID")),
            )
            if all(duplicate_key):
                if duplicate_key in seen_keys:
                    errors.append(
                        f"Row {row_number}: duplicate Employee ID + Pay Period; first seen on row "
                        f"{seen_keys[duplicate_key]}."
                    )
                else:
                    seen_keys[duplicate_key] = row_number
            records.append(record)

        if not records:
            errors.append("No employee data rows were found below the header.")
        if errors:
            raise InputValidationError(errors)
        return records
    finally:
        workbook.close()


def _write_merged_value(sheet: Any, coordinate: str, value: Any) -> Any:
    cell = sheet[coordinate]
    if isinstance(cell, MergedCell):
        for merged_range in sheet.merged_cells.ranges:
            if coordinate in merged_range:
                anchor = sheet.cell(merged_range.min_row, merged_range.min_col)
                anchor.value = value
                return anchor
        raise ValueError(f"{coordinate} is a merged cell without a containing merged range.")
    cell.value = value
    return cell


def write_employee_xlsx(
    record: EmployeeRecord,
    template_path: str | Path,
    output_path: str | Path,
    *,
    company: Mapping[str, str] | None = None,
) -> Path:
    """Copy and populate the native Excel payslip template."""

    template = Path(template_path)
    destination = Path(output_path)
    if not template.exists():
        raise FileNotFoundError(f"Payslip output template not found: {template}")
    destination.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(template, destination)

    workbook = load_workbook(destination)
    try:
        sheet = workbook["Payslip"] if "Payslip" in workbook.sheetnames else workbook.active
        company_values = dict(company or load_company_config())
        header_cells = {
            "G1": company_values["company_name"],
            "G2": company_values["address_line_1"],
            "G3": company_values["address_line_2"],
            "G4": f"Email: {company_values['email']}",
            "Q1": company_values["document_title"],
        }
        for coordinate, value in header_cells.items():
            _write_merged_value(sheet, coordinate, value)
        fixed_labels = {
            "Q2": "PAY PERIOD",
            "Q3": "MONTH",
            "Q4": "",
            "Q12": "",
            "A15": "EARNINGS (+)",
            "M15": "DEDUCTIONS (-)",
            "K16": "Earning Rs.",
            "S16": "Amount",
            "M17": "Emp Loan Advance",
            "A24": "NET PAY (Gross Earnings - Total Deductions)",
            "A26": "Amount in words:",
            "A28": "This is a computer-generated payslip and does not require a signature.",
            "A30": (
                "Yellow cells are editable inputs (employee details, earnings, deductions). "
                "All totals and Net Pay recalculate automatically."
            ),
        }
        for coordinate, value in fixed_labels.items():
            _write_merged_value(sheet, coordinate, value)
        text_cells = {
            "S3": record.text("Pay Period"),
            "C7": record.text("Employee ID"),
            "C8": record.text("Employee Name"),
            "C9": record.text("Date of Birth"),
            "C10": record.text("Gender"),
            "C11": record.text("Bank Name"),
            "C12": record.text("Bank Account No."),
            "C13": record.text("IFSC Code"),
            "K7": record.text("Date of Joining"),
            "K8": record.text("Designation"),
            "K9": record.text("Department"),
            "K10": record.text("Branch Location"),
            "K11": record.text("PAN / Aadhar ID"),
            "K12": record.text("ESI Account No."),
            "K13": record.text("UAN Account No."),
        }
        for coordinate, value in text_cells.items():
            target_cell = _write_merged_value(sheet, coordinate, value)
            target_cell.number_format = "@"

        day_cells = {
            "S7": "Month Days",
            "S8": "Full Days",
            "S9": "Half Days",
            "S10": "Absent Days",
            "S11": "Paid Days",
        }
        for coordinate, key in day_cells.items():
            value = record.data.get(key)
            sheet[coordinate] = float(value) if isinstance(value, Decimal) else None
            sheet[coordinate].number_format = "General"

        for row_index, (_, rate_key, earning_key) in enumerate(EARNING_ROWS, start=17):
            rate = record.data.get(rate_key)
            earning = record.data.get(earning_key)
            sheet[f"I{row_index}"] = float(rate) if isinstance(rate, Decimal) else None
            sheet[f"K{row_index}"] = float(earning) if isinstance(earning, Decimal) else 0.0
            sheet[f"I{row_index}"].number_format = '₹ #,##0.00'
            sheet[f"K{row_index}"].number_format = '₹ #,##0.00'

        for row_index, (_, amount_key) in enumerate(DEDUCTION_ROWS, start=17):
            amount = record.data.get(amount_key)
            sheet[f"S{row_index}"] = float(amount) if isinstance(amount, Decimal) else 0.0
            sheet[f"S{row_index}"].number_format = '₹ #,##0.00'

        sheet["K22"] = "=SUM(K17:K21)"
        sheet["S22"] = "=SUM(S17:S21)"
        sheet["S24"] = "=K22-S22"
        for coordinate in ("K22", "S22", "S24"):
            sheet[coordinate].number_format = '₹ #,##0.00'
        sheet["D26"] = amount_in_words(record.net_pay)

        sheet.sheet_view.showGridLines = False
        sheet.page_setup.orientation = "landscape"
        sheet.page_setup.paperSize = sheet.PAPERSIZE_LETTER
        sheet.page_setup.fitToWidth = 1
        sheet.page_setup.fitToHeight = 1
        sheet.sheet_properties.pageSetUpPr.fitToPage = True
        sheet.print_area = "A1:T30"
        sheet.page_margins.left = 0.2
        sheet.page_margins.right = 0.2
        sheet.page_margins.top = 0.35
        sheet.page_margins.bottom = 0.3
        sheet.page_margins.header = 0.0
        sheet.page_margins.footer = 0.0
        sheet.freeze_panes = None
        workbook.active = workbook.sheetnames.index(sheet.title)
        try:
            workbook.calculation.fullCalcOnLoad = True
            workbook.calculation.forceFullCalc = True
            workbook.calculation.calcMode = "auto"
        except AttributeError:
            pass
        workbook.save(destination)
    finally:
        workbook.close()
    return destination


def _register_pdf_fonts() -> tuple[str, str, str]:
    regular_name = "SunaarCourier"
    bold_name = "SunaarCourierBold"
    italic_name = "SunaarCourierItalic"
    font_dir = Path("C:/Windows/Fonts")
    paths = {
        regular_name: font_dir / "cour.ttf",
        bold_name: font_dir / "courbd.ttf",
        italic_name: font_dir / "couri.ttf",
    }
    try:
        for name, path in paths.items():
            if name not in pdfmetrics.getRegisteredFontNames():
                pdfmetrics.registerFont(TTFont(name, str(path)))
        return regular_name, bold_name, italic_name
    except Exception:
        return "Courier", "Courier-Bold", "Courier-Oblique"


def _indian_integer(value: int) -> str:
    sign = "-" if value < 0 else ""
    digits = str(abs(value))
    if len(digits) <= 3:
        return sign + digits
    last_three = digits[-3:]
    leading = digits[:-3]
    pairs: list[str] = []
    while leading:
        pairs.append(leading[-2:])
        leading = leading[:-2]
    return sign + ",".join(reversed(pairs)) + "," + last_three


def format_currency(value: Decimal) -> str:
    rounded = money(value)
    sign = "-" if rounded < 0 else ""
    absolute = abs(rounded)
    whole = int(absolute)
    paise = int((absolute - Decimal(whole)) * 100)
    return f"{sign}₹ {_indian_integer(whole)}.{paise:02d}"


_ONES = (
    "Zero",
    "One",
    "Two",
    "Three",
    "Four",
    "Five",
    "Six",
    "Seven",
    "Eight",
    "Nine",
    "Ten",
    "Eleven",
    "Twelve",
    "Thirteen",
    "Fourteen",
    "Fifteen",
    "Sixteen",
    "Seventeen",
    "Eighteen",
    "Nineteen",
)
_TENS = ("", "", "Twenty", "Thirty", "Forty", "Fifty", "Sixty", "Seventy", "Eighty", "Ninety")


def _words_under_thousand(number: int) -> str:
    parts: list[str] = []
    if number >= 100:
        parts.append(f"{_ONES[number // 100]} Hundred")
        number %= 100
        if number:
            parts.append("and")
    if number >= 20:
        tens = _TENS[number // 10]
        remainder = number % 10
        parts.append(f"{tens}-{_ONES[remainder]}" if remainder else tens)
    elif number:
        parts.append(_ONES[number])
    return " ".join(parts)


def integer_to_indian_words(number: int) -> str:
    if number == 0:
        return "Zero"
    if number < 0:
        return "Minus " + integer_to_indian_words(abs(number))
    parts: list[str] = []
    for divisor, label in ((10_000_000, "Crore"), (100_000, "Lakh"), (1_000, "Thousand")):
        if number >= divisor:
            group = number // divisor
            parts.append(f"{integer_to_indian_words(group)} {label}")
            number %= divisor
    if number:
        tail = _words_under_thousand(number)
        if parts and number < 100:
            parts.append("and")
        parts.append(tail)
    return " ".join(parts)


def amount_in_words(value: Decimal) -> str:
    rounded = money(value)
    prefix = "Minus " if rounded < 0 else ""
    absolute = abs(rounded)
    rupees = int(absolute)
    paise = int((absolute - Decimal(rupees)) * 100)
    text = prefix + integer_to_indian_words(rupees)
    if paise:
        text += f" and {integer_to_indian_words(paise)} Paise"
    return text + " Only"


def _pdf_draw_fitted(
    pdf: canvas.Canvas,
    text: str,
    x: float,
    y: float,
    width: float,
    font_name: str,
    font_size: float,
    *,
    align: str = "left",
    color: Any = HexColor("#404040"),
    padding: float = 2.0,
    minimum_size: float = 5.8,
) -> None:
    value = "" if text is None else str(text)
    size = font_size
    available = max(width - 2 * padding, 1)
    while size > minimum_size and pdfmetrics.stringWidth(value, font_name, size) > available:
        size -= 0.2
    if pdfmetrics.stringWidth(value, font_name, size) > available:
        ellipsis = "..."
        while value and pdfmetrics.stringWidth(value + ellipsis, font_name, size) > available:
            value = value[:-1]
        value += ellipsis
    pdf.setFont(font_name, size)
    pdf.setFillColor(color)
    if align == "right":
        pdf.drawRightString(x + width - padding, y, value)
    elif align == "center":
        pdf.drawCentredString(x + width / 2, y, value)
    else:
        pdf.drawString(x + padding, y, value)


def _pdf_cell(
    pdf: canvas.Canvas,
    x: float,
    y: float,
    width: float,
    height: float,
    text: str = "",
    *,
    fill: str | None = None,
    stroke: str | None = "#B7B7B7",
    font: str,
    font_size: float = 8.05,
    bold: bool = False,
    align: str = "left",
    text_color: str = "#404040",
) -> None:
    if fill:
        pdf.setFillColor(HexColor(fill))
        pdf.rect(x, y, width, height, fill=1, stroke=0)
    if stroke:
        pdf.setStrokeColor(HexColor(stroke))
        pdf.setLineWidth(0.45)
        pdf.rect(x, y, width, height, fill=0, stroke=1)
    baseline = y + (height - font_size) / 2 + 1.2
    _pdf_draw_fitted(
        pdf,
        text,
        x,
        baseline,
        width,
        font,
        font_size,
        align=align,
        color=HexColor(text_color),
    )


def render_record_pdf(
    record: EmployeeRecord,
    output_path: str | Path,
    *,
    company: Mapping[str, str] | None = None,
    logo_path: str | Path | None = None,
) -> Path:
    """Render a one-page PDF fallback matching the attached payslip layout."""

    destination = Path(output_path)
    destination.parent.mkdir(parents=True, exist_ok=True)
    config = dict(company or load_company_config())
    logo = Path(logo_path) if logo_path else default_logo_path()
    regular, bold, italic = _register_pdf_fonts()

    pdf = canvas.Canvas(str(destination), pagesize=landscape(letter), pageCompression=1)
    pdf.setTitle(f"Payslip - {record.text('Employee Name')} - {record.text('Pay Period')}")
    pdf.setAuthor(config["company_name"])
    pdf.setSubject("Employee payslip")

    navy = "#1F3864"
    section_blue = "#D9E2F3"
    input_yellow = "#FFF2CC"
    total_green = "#D6E4D0"
    header_gray = "#F2F2F2"
    grid = "#B7B7B7"
    dark = "#404040"

    left = 15.12
    content_width = 762.24

    # Header band.
    header_y = 481.56
    header_h = 58.44
    pdf.setFillColor(HexColor(navy))
    pdf.rect(left, header_y, content_width, header_h, fill=1, stroke=0)
    if logo.exists():
        pdf.drawImage(str(logo), 31.68, 481.80, 58.68, 58.08, preserveAspectRatio=True, mask="auto")
    _pdf_draw_fitted(pdf, config["company_name"], 95, 524.0, 570, bold, 19.2, align="center", color=white)
    _pdf_draw_fitted(pdf, config["address_line_1"], 95, 508.0, 570, regular, 7.25, align="center", color=white)
    _pdf_draw_fitted(pdf, config["address_line_2"], 95, 498.7, 570, regular, 7.25, align="center", color=white)
    _pdf_draw_fitted(pdf, f"Email: {config['email']}", 95, 483.5, 570, bold, 7.35, align="center", color=white)
    _pdf_draw_fitted(pdf, config["document_title"], 682, 524.5, 82, bold, 12.86, align="center", color=white)
    _pdf_draw_fitted(pdf, record.text("Pay Period"), 682, 495.3, 82, bold, 12.86, align="center", color=white)

    # Employee details heading.
    section_y = 457.92
    section_h = 12.36
    pdf.setFillColor(HexColor(section_blue))
    pdf.rect(left, section_y, content_width, section_h, fill=1, stroke=0)
    _pdf_draw_fitted(pdf, "EMPLOYEE DETAILS", left + 7, 461.3, 180, bold, 8.78, color=HexColor(navy))

    # Employee rows: three label/value groups.
    row_h = 11.64
    y_top = section_y
    left_group = (left, 93.0, 235.0)
    middle_x = left + 328.0
    middle_group = (middle_x, 93.0, 229.0)
    right_x = middle_x + 322.0
    right_group = (right_x, 72.0, 40.24)
    left_rows = (
        ("Employee ID", "Employee ID"),
        ("Employee Name", "Employee Name"),
        ("Date of Birth", "Date of Birth"),
        ("Gender", "Gender"),
        ("Bank Name", "Bank Name"),
        ("Bank Account No.", "Bank Account No."),
        ("IFSC Code", "IFSC Code"),
    )
    middle_rows = (
        ("Date of Joining", "Date of Joining"),
        ("Designation", "Designation"),
        ("Department", "Department"),
        ("Branch Location", "Branch Location"),
        ("PAN / Aadhar ID", "PAN / Aadhar ID"),
        ("ESI Account No.", "ESI Account No."),
        ("UAN Account No.", "UAN Account No."),
    )
    attendance_rows = (
        ("Month Days", "Month Days"),
        ("Full Days", "Full Days"),
        ("Half Days", "Half Days"),
        ("Absent Days", "Absent Days"),
        ("Paid Days", "Paid Days"),
    )
    for index in range(7):
        y = y_top - (index + 1) * row_h
        label, key = left_rows[index]
        _pdf_cell(pdf, left_group[0], y, left_group[1], row_h, label, stroke=None, font=bold, font_size=8.05)
        _pdf_cell(pdf, left_group[0] + left_group[1], y, left_group[2], row_h, record.text(key), fill=input_yellow, stroke=grid, font=regular)
        label, key = middle_rows[index]
        _pdf_cell(pdf, middle_group[0], y, middle_group[1], row_h, label, stroke=None, font=bold, font_size=8.05)
        _pdf_cell(pdf, middle_group[0] + middle_group[1], y, middle_group[2], row_h, record.text(key), fill=input_yellow, stroke=grid, font=regular)
        if index < len(attendance_rows):
            label, key = attendance_rows[index]
            _pdf_cell(pdf, right_group[0], y, right_group[1], row_h, label, stroke=None, font=bold, font_size=8.05)
            _pdf_cell(pdf, right_group[0] + right_group[1], y, right_group[2], row_h, record.text(key), fill=input_yellow, stroke=grid, font=regular, align="center")

    # Earnings and deductions heading.
    earnings_section_y = 352.56
    pdf.setFillColor(HexColor(section_blue))
    pdf.rect(left, earnings_section_y, content_width, section_h, fill=1, stroke=0)
    earnings_width = 419.2
    _pdf_draw_fitted(pdf, "EARNINGS (+)", left + 7, earnings_section_y + 3.3, 180, bold, 8.78, color=HexColor(navy))
    _pdf_draw_fitted(pdf, "DEDUCTIONS (-)", left + earnings_width + 7, earnings_section_y + 3.3, 180, bold, 8.78, color=HexColor(navy))

    columns = (232.5, 94.0, 92.7, 229.0, 114.04)
    x_positions = [left]
    for width in columns[:-1]:
        x_positions.append(x_positions[-1] + width)
    header_h2 = 12.0
    table_y_top = earnings_section_y
    header_y2 = table_y_top - header_h2
    headers = (
        ("Description", "left"),
        ("Rate of Wages", "center"),
        ("Earning Rs.", "right"),
        ("Description", "left"),
        ("Amount", "right"),
    )
    for x, width, (label, align) in zip(x_positions, columns, headers):
        _pdf_cell(pdf, x, header_y2, width, header_h2, label, fill=header_gray, stroke=grid, font=bold, font_size=8.05, align=align)

    data_h = 15.5
    for index, ((earning_label, rate_key, earning_key), (deduction_label, deduction_key)) in enumerate(zip(EARNING_ROWS, DEDUCTION_ROWS)):
        y = header_y2 - (index + 1) * data_h
        values = (
            (earning_label, "left", regular, None),
            (format_currency(record.number(rate_key)) if record.data.get(rate_key) is not None else "", "right", regular, input_yellow),
            (format_currency(record.number(earning_key)), "right", regular, input_yellow),
            (deduction_label, "left", regular, None),
            (format_currency(record.number(deduction_key)), "right", regular, input_yellow),
        )
        for x, width, (text, align, font_name, fill) in zip(x_positions, columns, values):
            _pdf_cell(pdf, x, y, width, data_h, text, fill=fill, stroke=grid, font=font_name, font_size=8.05, align=align)

    totals_h = 17.16
    totals_y = header_y2 - 5 * data_h - totals_h
    _pdf_cell(pdf, x_positions[0], totals_y, columns[0] + columns[1], totals_h, "GROSS EARNINGS", fill=total_green, stroke=grid, font=bold, font_size=8.05)
    _pdf_cell(pdf, x_positions[2], totals_y, columns[2], totals_h, format_currency(record.gross_earnings), fill=total_green, stroke=grid, font=bold, font_size=8.4, align="right", text_color="#000000")
    _pdf_cell(pdf, x_positions[3], totals_y, columns[3], totals_h, "TOTAL DEDUCTIONS", fill=total_green, stroke=grid, font=bold, font_size=8.05)
    _pdf_cell(pdf, x_positions[4], totals_y, columns[4], totals_h, format_currency(record.total_deductions), fill=total_green, stroke=grid, font=bold, font_size=8.4, align="right", text_color="#000000")

    # Net pay bar and notes.
    net_y = 219.72
    net_h = 15.24
    pdf.setFillColor(HexColor(navy))
    pdf.rect(left, net_y, content_width, net_h, fill=1, stroke=0)
    _pdf_draw_fitted(pdf, "NET PAY (Gross Earnings - Total Deductions)", left + 7, net_y + 4.2, 560, bold, 11.18, color=white)
    _pdf_draw_fitted(pdf, format_currency(record.net_pay), left + 595, net_y + 4.2, 165, bold, 11.18, align="right", color=white)

    _pdf_draw_fitted(pdf, "Amount in words:", left, 199.8, 95, bold, 7.2, color=HexColor(dark))
    _pdf_draw_fitted(pdf, amount_in_words(record.net_pay), left + 94, 199.8, 585, italic, 7.2, color=HexColor("#808080"))
    _pdf_draw_fitted(
        pdf,
        "This is a computer-generated payslip and does not require a signature.",
        left + 190,
        175.0,
        390,
        italic,
        6.37,
        align="center",
        color=HexColor("#808080"),
    )
    _pdf_draw_fitted(pdf, "Legend:", left, 151.0, 95, bold, 7.2, color=HexColor(dark))
    _pdf_draw_fitted(
        pdf,
        "Yellow cells were populated from the bulk Excel upload. Totals and Net Pay were calculated automatically.",
        left + 94,
        151.0,
        655,
        italic,
        7.2,
        color=HexColor("#808080"),
    )

    pdf.showPage()
    pdf.save()
    return destination


class ExcelPdfSession:
    """One hidden Excel instance reused across a whole batch."""

    def __init__(self) -> None:
        self.excel: Any | None = None
        self.pythoncom: Any | None = None

    def __enter__(self) -> "ExcelPdfSession":
        try:
            import pythoncom  # type: ignore
            import win32com.client  # type: ignore

            pythoncom.CoInitialize()
            self.pythoncom = pythoncom
            self.excel = win32com.client.DispatchEx("Excel.Application")
            self.excel.Visible = False
            self.excel.DisplayAlerts = False
            self.excel.AskToUpdateLinks = False
        except Exception as exc:
            self.close()
            raise RuntimeError(f"Microsoft Excel PDF export is unavailable: {exc}") from exc
        return self

    def export(self, workbook_path: Path, pdf_path: Path) -> None:
        if self.excel is None:
            raise RuntimeError("Excel PDF session is not open.")
        book = None
        try:
            book = self.excel.Workbooks.Open(
                str(workbook_path.resolve()),
                UpdateLinks=0,
                ReadOnly=False,
                AddToMru=False,
            )
            self.excel.CalculateFullRebuild()
            book.Save()
            sheet = book.Worksheets("Payslip")
            sheet.ExportAsFixedFormat(0, str(pdf_path.resolve()))
            if not pdf_path.exists() or pdf_path.stat().st_size < 1_000:
                raise RuntimeError("Excel returned without creating a valid PDF file.")
        finally:
            if book is not None:
                book.Close(SaveChanges=True)

    def close(self) -> None:
        if self.excel is not None:
            try:
                self.excel.Quit()
            except Exception:
                pass
            self.excel = None
        if self.pythoncom is not None:
            try:
                self.pythoncom.CoUninitialize()
            except Exception:
                pass
            self.pythoncom = None

    def __exit__(self, exc_type: Any, exc: Any, traceback: Any) -> None:
        self.close()


def safe_filename(value: str, fallback: str = "Payslip", max_length: int = 120) -> str:
    cleaned = re.sub(r"[<>:\"/\\|?*\x00-\x1F]", "_", value)
    cleaned = re.sub(r"\s+", "_", cleaned).strip(" ._")
    cleaned = re.sub(r"_+", "_", cleaned)
    return (cleaned or fallback)[:max_length].rstrip(" ._")


def record_basename(record: EmployeeRecord) -> str:
    return safe_filename(
        f"{record.text('Pay Period')}_{record.text('Employee ID')}_{record.text('Employee Name')}_Payslip"
    )


def _write_manifest(path: Path, rows: list[dict[str, str]]) -> None:
    fieldnames = (
        "Source Row",
        "Pay Period",
        "Employee ID",
        "Employee Name",
        "Gross Earnings",
        "Total Deductions",
        "Net Pay",
        "Excel File",
        "PDF File",
        "PDF Backend",
        "Warnings",
    )
    with path.open("w", encoding="utf-8-sig", newline="") as stream:
        writer = csv.DictWriter(stream, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)


def _zip_run(run_directory: Path, zip_path: Path) -> None:
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as archive:
        for path in sorted(run_directory.rglob("*")):
            if path.is_file():
                archive.write(path, path.relative_to(run_directory).as_posix())


def generate_bulk_payslips(
    input_workbook: str | Path,
    output_root: str | Path,
    *,
    output_template: str | Path | None = None,
    company_config: str | Path | None = None,
    logo_path: str | Path | None = None,
    prefer_excel_pdf: bool = True,
    progress: ProgressCallback | None = None,
) -> BulkGenerationResult:
    """Generate one editable XLSX and one PDF per validated input row."""

    records = load_employee_records(input_workbook)
    template = Path(output_template) if output_template else default_output_template_path()
    if not template.exists():
        raise FileNotFoundError(f"Payslip output template not found: {template}")

    root = Path(output_root)
    root.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y-%m-%d_%H%M%S")
    run_directory = root / f"Payslips_{timestamp}"
    counter = 2
    while run_directory.exists():
        run_directory = root / f"Payslips_{timestamp}_{counter}"
        counter += 1
    excel_directory = run_directory / "Excel"
    pdf_directory = run_directory / "PDF"
    excel_directory.mkdir(parents=True)
    pdf_directory.mkdir(parents=True)

    company = load_company_config(Path(company_config) if company_config else None)
    resolved_logo = Path(logo_path) if logo_path else default_logo_path()
    total_steps = len(records) * 2
    manifest_rows: list[dict[str, str]] = []
    output_pairs: list[tuple[EmployeeRecord, Path, Path, dict[str, str]]] = []
    warnings: list[str] = []

    for index, record in enumerate(records, start=1):
        basename = record_basename(record)
        excel_path = excel_directory / f"{basename}.xlsx"
        pdf_path = pdf_directory / f"{basename}.pdf"
        if excel_path.exists() or any(pair[1].name.lower() == excel_path.name.lower() for pair in output_pairs):
            basename = safe_filename(f"{basename}_row_{record.source_row}")
            excel_path = excel_directory / f"{basename}.xlsx"
            pdf_path = pdf_directory / f"{basename}.pdf"
        if progress:
            progress(index - 1, total_steps, f"Creating Excel payslip {index}/{len(records)}")
        write_employee_xlsx(record, template, excel_path, company=company)
        row = {
            "Source Row": str(record.source_row),
            "Pay Period": record.text("Pay Period"),
            "Employee ID": record.text("Employee ID"),
            "Employee Name": record.text("Employee Name"),
            "Gross Earnings": decimal_plain(record.gross_earnings),
            "Total Deductions": decimal_plain(record.total_deductions),
            "Net Pay": decimal_plain(record.net_pay),
            "Excel File": f"Excel/{excel_path.name}",
            "PDF File": f"PDF/{pdf_path.name}",
            "PDF Backend": "",
            "Warnings": " | ".join(record.warnings),
        }
        warnings.extend(record.warnings)
        output_pairs.append((record, excel_path, pdf_path, row))

    pdf_backends: list[str] = []
    excel_session: ExcelPdfSession | None = None
    excel_session_error = ""
    if prefer_excel_pdf:
        try:
            excel_session = ExcelPdfSession().__enter__()
        except Exception as exc:
            excel_session_error = str(exc)
            warnings.append(excel_session_error + " Falling back to the built-in PDF renderer.")

    try:
        for index, (record, excel_path, pdf_path, manifest_row) in enumerate(output_pairs, start=1):
            if progress:
                progress(len(records) + index - 1, total_steps, f"Creating PDF {index}/{len(records)}")
            backend = "Built-in PDF renderer"
            if excel_session is not None:
                try:
                    excel_session.export(excel_path, pdf_path)
                    backend = "Microsoft Excel"
                except Exception as exc:
                    warning = (
                        f"Row {record.source_row}: Excel PDF export failed ({exc}); "
                        "the built-in PDF renderer was used."
                    )
                    record.warnings.append(warning)
                    warnings.append(warning)
                    render_record_pdf(record, pdf_path, company=company, logo_path=resolved_logo)
            else:
                render_record_pdf(record, pdf_path, company=company, logo_path=resolved_logo)
            manifest_row["PDF Backend"] = backend
            row_warnings = list(record.warnings)
            if excel_session_error:
                row_warnings.append(excel_session_error + " Built-in PDF renderer used.")
            manifest_row["Warnings"] = " | ".join(row_warnings)
            pdf_backends.append(backend)
            manifest_rows.append(manifest_row)
    finally:
        if excel_session is not None:
            excel_session.close()

    manifest_path = run_directory / "generation_manifest.csv"
    _write_manifest(manifest_path, manifest_rows)
    if warnings:
        notes_path = run_directory / "generation_notes.txt"
        notes_path.write_text(
            "Generation completed with the following warning(s):\n\n"
            + "\n".join(f"{index}. {warning}" for index, warning in enumerate(warnings, start=1)),
            encoding="utf-8",
        )
    zip_path = root / f"{run_directory.name}.zip"
    _zip_run(run_directory, zip_path)
    if progress:
        progress(total_steps, total_steps, f"Done: {len(records)} payslips generated")

    return BulkGenerationResult(
        run_directory=run_directory,
        zip_path=zip_path,
        generated_count=len(records),
        warnings=tuple(warnings),
        pdf_backends=tuple(sorted(set(pdf_backends))),
    )
