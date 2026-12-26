"""Small data classes shared by the engine and the GUI."""
from __future__ import annotations

from dataclasses import dataclass, field
from decimal import Decimal
from typing import Dict, List, Optional

ERROR = "ERROR"
WARNING = "WARNING"


@dataclass
class Issue:
    severity: str                 # ERROR | WARNING
    excel_row: Optional[int]      # row number in the Excel file (None = file level)
    doc_no: str
    field: str                    # Excel column name the user should look at
    message: str


@dataclass
class Invoice:
    doc_no: str
    excel_rows: List[int] = field(default_factory=list)
    header: Dict[str, object] = field(default_factory=dict)     # buyer + document fields
    items: List[Dict[str, object]] = field(default_factory=list)
    totals: Dict[str, Decimal] = field(default_factory=dict)    # invoice-level values
    provided_totals: Dict[str, Optional[Decimal]] = field(default_factory=dict)
    has_error: bool = False


@dataclass
class TypeSummary:
    """Totals for one document type (Tax Invoice / Credit Note / Debit Note)."""
    doc_type: str
    documents: int = 0
    items: int = 0
    taxable: Decimal = Decimal("0")
    sgst: Decimal = Decimal("0")
    cgst: Decimal = Decimal("0")
    igst: Decimal = Decimal("0")
    other: Decimal = Decimal("0")
    round_off: Decimal = Decimal("0")
    total: Decimal = Decimal("0")
    files: List[str] = field(default_factory=list)


@dataclass
class RunResult:
    ok: bool = False                          # True when a JSON file was written
    fatal_error: Optional[str] = None
    sheet_name: str = ""
    excel_rows: int = 0
    invoices_total: int = 0
    invoices_written: int = 0
    invoices_skipped: int = 0
    items_written: int = 0
    taxable_value: Decimal = Decimal("0")
    sgst_total: Decimal = Decimal("0")
    cgst_total: Decimal = Decimal("0")
    igst_total: Decimal = Decimal("0")
    other_charges_total: Decimal = Decimal("0")
    round_off_total: Decimal = Decimal("0")
    invoice_value: Decimal = Decimal("0")
    summaries: Dict[str, "TypeSummary"] = field(default_factory=dict)
    issues: List[Issue] = field(default_factory=list)
    output_files: List[str] = field(default_factory=list)
    elapsed: float = 0.0
    cancelled: bool = False

    @property
    def errors(self) -> int:
        return sum(1 for i in self.issues if i.severity == ERROR)

    @property
    def warnings(self) -> int:
        return sum(1 for i in self.issues if i.severity == WARNING)
