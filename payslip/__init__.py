"""Sunaar bulk payslip generation package."""

from .generator import (
    BulkGenerationResult,
    InputValidationError,
    generate_bulk_payslips,
    load_employee_records,
)

__all__ = [
    "BulkGenerationResult",
    "InputValidationError",
    "generate_bulk_payslips",
    "load_employee_records",
]
