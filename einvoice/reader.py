"""Reads the accounts team's Excel sheet.

* Works with .xlsx and .xlsm (the government template) - no macros are run.
* Columns are found by *header name*, not by position, so extra/missing/re-ordered
  columns do not matter.  Both the short 34-column sheet and the full 88-column
  "eInvoice" template sheet are understood.
* Uses openpyxl's read-only streaming mode, so 500 rows or 50,000 rows are read
  without loading the whole workbook into memory.
"""
from __future__ import annotations

import re
from typing import Callable, Dict, List, Optional, Tuple

from openpyxl import load_workbook

ProgressFn = Optional[Callable[[float, str], None]]


class ExcelReadError(Exception):
    """Raised for problems that make the whole file unusable."""


def norm(text) -> str:
    """'Sgst Amt(Rs)' -> 'sgstamtrs' ; 'Document Date (DD/MM/YYYY) *' -> 'documentdateddmmyyyy'."""
    return re.sub(r"[^a-z0-9]", "", str(text).lower())


# normalised header -> canonical field.  A tuple means "first occurrence, second
# occurrence" (the template has two 'Discount' and two 'Other Charges' columns:
# one per item, one per invoice).
HEADER_ALIASES: Dict[str, object] = {
    "supplytypecode": "sup_type", "supplytype": "sup_type",
    "reversecharge": "rev_charge",
    "ecommgstin": "ecom_gstin",
    "igstonintra": "igst_on_intra",
    "documenttype": "doc_type",
    "documentnumber": "doc_no",
    "documentdateddmmyyyy": "doc_date", "documentdate": "doc_date",
    "buyergstin": "b_gstin",
    "buyerlegalname": "b_name",
    "buyerpos": "b_pos",
    "buyeraddr1": "b_addr1",
    "buyeraddr2": "b_addr2",
    "buyerlocation": "b_loc",
    "buyerpincode": "b_pin",
    "buyerstate": "b_state",
    "slno": "sl_no",
    "productdescription": "desc",
    "isservice": "is_service",
    "hsncode": "hsn",
    "quantity": "qty",
    "unit": "unit",
    "unitprice": "unit_price",
    "grossamount": "gross",
    "discount": ("disc_item", "disc_total"),
    "pretaxvalue": "pretax",
    "sellergstin": "s_gstin", "sellerlegalname": "s_name",
    "tradename": "s_trade", "sellertradename": "s_trade",
    "selleraddr1": "s_addr1", "selleraddr2": "s_addr2", "sellerlocation": "s_loc",
    "sellerpincode": "s_pin", "sellerstate": "s_state",
    "phoneno": "s_phone", "sellerphoneno": "s_phone", "sellerphone": "s_phone",
    "emailid": "s_email", "selleremailid": "s_email", "selleremail": "s_email",
    "taxablevalue": "ass_amt",
    "gstrate": "gst_rate",
    "sgstamtrs": "sgst_amt", "cgstamtrs": "cgst_amt", "igstamtrs": "igst_amt",
    "cessrate": "ces_rt",
    "cessamtadvalrs": "ces_amt",
    "cessnonadvalamtrs": "ces_nonadv",
    "statecessrate": "stces_rt",
    "statecessadvalamtrs": "stces_amt",
    "statecessnonadvalamtrs": "stces_nonadv",
    "othercharges": ("oth_item", "oth_total"),
    "itemtotal": "tot_item_val",
    "totaltaxablevalue": "ass_val",
    "sgstamt": "sgst_val", "cgstamt": "cgst_val", "igstamt": "igst_val",
    "cessamt": "ces_val",
    "statecessamt": "stces_val",
    "roundoff": "rnd",
    "totalinvoicevalue": "tot_inv_val",
}

# Columns without which we cannot build an invoice at all.
REQUIRED_FIELDS = {
    "doc_no": "Document Number", "doc_date": "Document Date (DD/MM/YYYY)",
    "b_gstin": "Buyer GSTIN", "b_name": "Buyer Legal Name",
    "b_addr1": "Buyer Addr1", "b_loc": "Buyer Location",
    "b_pin": "Buyer Pin Code", "b_state": "Buyer State",
    "sl_no": "Sl.No.", "desc": "Product Description", "is_service": "Is_Service",
    "hsn": "HSN code", "qty": "Quantity", "unit": "Unit",
    "unit_price": "Unit Price", "gross": "Gross Amount",
    "ass_amt": "Taxable Value", "gst_rate": "GST Rate (%)",
    "sgst_amt": "Sgst Amt(Rs)", "cgst_amt": "Cgst Amt (Rs)",
    "igst_amt": "Igst Amt (Rs)", "tot_item_val": "Item Total",
    "rnd": "Round off", "tot_inv_val": "Total Invoice value",
}

MAX_HEADER_SEARCH_ROWS = 30
MAX_CONSECUTIVE_BLANK_ROWS = 1000   # stop on sheets with thousands of formatted empty rows


class SheetData:
    """Rows of one sheet, each a dict {canonical_field: raw_value, '_row': excel_row}."""

    def __init__(self, sheet_name: str, header_row: int, rows: List[dict],
                 found_fields: set):
        self.sheet_name = sheet_name
        self.header_row = header_row
        self.rows = rows
        self.found_fields = found_fields


def _map_headers(header_values) -> Dict[int, str]:
    """column index -> canonical field."""
    seen: Dict[str, int] = {}
    mapping: Dict[int, str] = {}
    for idx, value in enumerate(header_values):
        if value is None:
            continue
        key = norm(value)
        target = HEADER_ALIASES.get(key)
        if target is None:
            continue
        if isinstance(target, tuple):
            n = seen.get(key, 0)
            seen[key] = n + 1
            if n >= len(target):
                continue
            target = target[n]
        elif target in mapping.values():
            continue                      # keep the first column with that name
        mapping[idx] = target
    return mapping


def _find_header(ws) -> Optional[Tuple[int, Dict[int, str]]]:
    for r_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=MAX_HEADER_SEARCH_ROWS,
                                             values_only=True), start=1):
        mapping = _map_headers(row)
        fields = set(mapping.values())
        if {"doc_no", "b_gstin"} <= fields and len(fields) >= 10:
            return r_idx, mapping
    return None


def read_sheet(path: str, progress: ProgressFn = None) -> SheetData:
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
    except FileNotFoundError:
        raise ExcelReadError(f"File not found:\n{path}")
    except Exception as exc:                                   # corrupt / password-protected / wrong type
        raise ExcelReadError(
            "This file could not be opened as an Excel workbook.\n"
            "Is it password-protected, open in another program, or not a .xlsx/.xlsm file?\n\n"
            f"Technical detail: {exc}")

    try:
        # try the sheet named like the government template first, then every other sheet
        names = sorted(wb.sheetnames, key=lambda n: 0 if norm(n) == "einvoice" else 1)
        chosen = None
        for name in names:
            ws = wb[name]
            found = _find_header(ws)
            if found:
                chosen = (name, ws, found)
                break
        if chosen is None:
            raise ExcelReadError(
                "Could not find the header row in any sheet.\n"
                "The sheet must contain columns such as 'Document Number' and 'Buyer GSTIN'.")

        name, ws, (header_row, mapping) = chosen
        fields_found = set(mapping.values())
        missing = [label for f, label in REQUIRED_FIELDS.items() if f not in fields_found]
        if missing:
            raise ExcelReadError(
                "These required columns are missing from sheet "
                f"'{name}':\n  • " + "\n  • ".join(missing))

        total_hint = ws.max_row or 0
        rows: List[dict] = []
        blank_run = 0
        for r_idx, row in enumerate(ws.iter_rows(min_row=header_row + 1, values_only=True),
                                    start=header_row + 1):
            rec = {"_row": r_idx}
            non_empty = False
            for col, field in mapping.items():
                if col >= len(row):
                    continue
                v = row[col]
                if isinstance(v, str):
                    v = v.strip()
                    if v == "":
                        v = None
                if v is not None:
                    non_empty = True
                rec[field] = v
            if not non_empty:
                blank_run += 1
                if blank_run >= MAX_CONSECUTIVE_BLANK_ROWS:
                    break
                continue
            blank_run = 0
            # the government template has a technical row ('colDocno', ...) under the header
            if norm(rec.get("doc_no", "")) == "coldocno":
                continue
            rows.append(rec)
            if progress and len(rows) % 200 == 0 and total_hint:
                progress(min(r_idx / total_hint, 1.0), f"Reading Excel… {len(rows):,} rows")
        if not rows:
            raise ExcelReadError(f"Sheet '{name}' has a header row but no data rows below it.")
        return SheetData(name, header_row, rows, fields_found)
    finally:
        wb.close()
