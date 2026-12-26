"""The one function the GUI (and the command line) calls: `generate()`.

    Excel file -> read -> build invoices -> validate -> write JSON file(s)

Progress is reported through a callback `progress(fraction 0..1, message)` so the GUI
can drive a progress bar from a background thread.  `cancel` is an optional
threading.Event that stops the run between stages.
"""
from __future__ import annotations

import os
import time
from datetime import datetime
from decimal import Decimal
from typing import Callable, List, Optional

from . import constants as C
from .builder import build_invoices
from .masters import DOC_TYPE_ORDER
from .models import ERROR, Invoice, Issue, RunResult, TypeSummary
from .reader import ExcelReadError, read_sheet
from .validator import validate
from .writer import write_json_files

ProgressFn = Optional[Callable[[float, str], None]]


def default_output_name() -> str:
    return "E-INVOICE_" + datetime.now().strftime("%d%m%Y_%H%M%S")


def generate(input_path: str,
             output_dir: Optional[str] = None,
             skip_invalid: bool = False,
             max_mb: Optional[float] = C.DEFAULT_MAX_FILE_MB,
             progress: ProgressFn = None,
             cancel=None,
             base_name: Optional[str] = None,
             sort_by_doc_no: bool = True,
             separate_by_type: bool = True) -> RunResult:
    t0 = time.perf_counter()
    res = RunResult()

    def report(frac: float, msg: str):
        if progress:
            progress(max(0.0, min(frac, 1.0)), msg)

    def cancelled() -> bool:
        if cancel is not None and cancel.is_set():
            res.cancelled = True
            res.elapsed = time.perf_counter() - t0
            return True
        return False

    try:
        # ---- 1. read (0 - 40 %) --------------------------------------------------
        report(0.0, "Opening Excel file…")
        sheet = read_sheet(input_path, progress=lambda f, m: report(0.02 + f * 0.38, m))
        res.sheet_name, res.excel_rows = sheet.sheet_name, len(sheet.rows)
        if cancelled():
            return res

        # ---- 2. build (40 - 60 %) ------------------------------------------------
        report(0.40, f"Reading {len(sheet.rows):,} rows into invoices…")
        issues: List[Issue] = []
        invoices = build_invoices(sheet.rows, issues)
        res.invoices_total = len(invoices)
        if cancelled():
            return res

        # ---- 3. validate (60 - 85 %) ---------------------------------------------
        n = len(invoices)
        for i, inv in enumerate(invoices, start=1):
            validate(inv, issues)
            if i % 50 == 0 or i == n:
                report(0.60 + 0.25 * i / n, f"Checking invoices… {i:,} of {n:,}")
                if cancelled():
                    return res
        res.issues = _sorted_issues(issues)

        # ---- 4. decide what to write -----------------------------------------------
        bad = [inv for inv in invoices if inv.has_error]
        good = [inv for inv in invoices if not inv.has_error]
        if bad and not skip_invalid:
            res.invoices_skipped = len(bad)
            res.fatal_error = None
            report(1.0, f"Stopped - {len(bad):,} invoice(s) have errors")
            res.elapsed = time.perf_counter() - t0
            return res                                  # nothing written, user fixes Excel first
        res.invoices_skipped = len(bad)
        if not good:
            res.fatal_error = "No valid invoices to write."
            res.elapsed = time.perf_counter() - t0
            return res

        # ---- 5. write (85 - 100 %) -------------------------------------------------
        report(0.88, f"Writing JSON for {len(good):,} documents…")
        out_dir = output_dir or os.path.dirname(os.path.abspath(input_path))
        zero = Decimal("0")

        # one file per document type (Invoice / Credit Note / Debit Note), or everything in one file
        by_type = {t: [i for i in good if i.header["doc_type"] == t] for t in DOC_TYPE_ORDER}
        by_type = {t: v for t, v in by_type.items() if v}
        batches = list(by_type.items()) if separate_by_type else [("-".join(by_type), good)]
        for token, invs in batches:
            if sort_by_doc_no:                          # the reference files are in Document Number order
                invs.sort(key=lambda inv: inv.doc_no)
            dates = [datetime.strptime(i.header["doc_date"], "%d/%m/%Y") for i in invs]
            span = f"{min(dates):%d-%m-%Y}_TO_{max(dates):%d-%m-%Y}"
            if base_name:
                name = base_name if len(batches) == 1 else f"{base_name}_{token}"
            else:
                name = f"E-INVOICE_V1_JSON_{token}_{span}"
            paths = write_json_files(invs, out_dir, name, max_mb, avoid_overwrite=base_name is None)
            res.output_files.extend(paths)
            for t in {i.header["doc_type"] for i in invs}:      # types present in this batch
                res.summaries.setdefault(t, TypeSummary(doc_type=t)).files.extend(paths)

        for t, invs in by_type.items():
            sm = res.summaries.setdefault(t, TypeSummary(doc_type=t))
            sm.documents = len(invs)
            sm.items = sum(len(i.items) for i in invs)
            sm.taxable = sum((i.totals["AssVal"] for i in invs), zero)
            sm.sgst = sum((i.totals["SgstVal"] for i in invs), zero)
            sm.cgst = sum((i.totals["CgstVal"] for i in invs), zero)
            sm.igst = sum((i.totals["IgstVal"] for i in invs), zero)
            # Other Charges = item-level charges (+ any invoice-level charge)
            sm.other = sum((i.totals["OthChrg"] + sum((it["OthChrg"] or zero for it in i.items), zero)
                            for i in invs), zero)
            sm.round_off = sum((i.totals["RndOffAmt"] for i in invs), zero)
            sm.total = sum((i.totals["TotInvVal"] for i in invs), zero)

        res.invoices_written = len(good)
        res.items_written = sum(len(i.items) for i in good)
        res.taxable_value = sum((s_.taxable for s_ in res.summaries.values()), zero)
        res.sgst_total = sum((s_.sgst for s_ in res.summaries.values()), zero)
        res.cgst_total = sum((s_.cgst for s_ in res.summaries.values()), zero)
        res.igst_total = sum((s_.igst for s_ in res.summaries.values()), zero)
        res.other_charges_total = sum((s_.other for s_ in res.summaries.values()), zero)
        res.round_off_total = sum((s_.round_off for s_ in res.summaries.values()), zero)
        res.invoice_value = sum((s_.total for s_ in res.summaries.values()), zero)
        res.ok = True
        report(1.0, "Done")
    except ExcelReadError as exc:
        res.fatal_error = str(exc)
    except PermissionError as exc:
        res.fatal_error = ("Could not save the JSON file - the folder may be read-only or the file is "
                           f"open in another program.\n\n{exc}")
    except Exception as exc:                            # last-resort net: never crash the GUI
        res.fatal_error = f"Unexpected error: {type(exc).__name__}: {exc}"
    res.elapsed = time.perf_counter() - t0
    return res


def _sorted_issues(issues: List[Issue]) -> List[Issue]:
    return sorted(issues, key=lambda i: (0 if i.severity == ERROR else 1, i.excel_row or 0))
