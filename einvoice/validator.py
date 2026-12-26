"""Business-rule checks on built invoices.

Severity policy
  ERROR   - the e-invoice portal would reject it (or the data is clearly wrong).
            The invoice is not written unless the user chooses "skip invoices with errors".
  WARNING - worth a look, but the portal accepts it (small rounding differences,
            unusual GST rate, ...).  The invoice is still written.
"""
from __future__ import annotations

import re
from datetime import date, datetime
from decimal import Decimal
from typing import List

from . import constants as C
from .masters import (EXPORT_TYPES, KNOWN_GST_RATES, RCM_TYPES, SEZ_TYPES, VALID_STATE_CODES, VALID_UNIT_CODES,
                      WOP_TYPES, state_code_of)
from .models import ERROR, WARNING, Invoice, Issue

D0 = Decimal("0")
TOL_EXACT = Decimal("0.011")     # below this a difference is just paise-level rounding
TOL_PORTAL = Decimal("1.00")     # the portal accepts differences up to Rs 1

_GSTIN_RE = re.compile(r"^\d{2}[A-Z]{5}\d{4}[A-Z][1-9A-Z]Z[0-9A-Z]$")
_DOCNO_RE = re.compile(r"^[A-Za-z1-9][A-Za-z0-9/\-]{0,15}$")
_CHARS = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ"


def gstin_check_digit_ok(gstin: str) -> bool:
    """Standard GSTIN mod-36 checksum (15th character)."""
    total = 0
    for i, ch in enumerate(gstin[:14]):
        v = _CHARS.index(ch) * (1 if i % 2 == 0 else 2)
        total += v // 36 + v % 36
    return _CHARS[(36 - total % 36) % 36] == gstin[14]


class _Reporter:
    def __init__(self, inv: Invoice, issues: List[Issue]):
        self.inv, self.issues = inv, issues

    def error(self, row, field, msg):
        self.inv.has_error = True
        self.issues.append(Issue(ERROR, row, self.inv.doc_no, field, msg))

    def warn(self, row, field, msg):
        self.issues.append(Issue(WARNING, row, self.inv.doc_no, field, msg))

    def compare(self, row, field, expected: Decimal, actual: Decimal, what: str):
        """Grade a numeric difference: ok / warning / error."""
        diff = abs(expected - actual)
        if diff <= TOL_EXACT:
            return
        q = Decimal("0.01")
        msg = (f"{what}: Excel has {actual.quantize(q)}, expected {expected.quantize(q)} "
               f"(difference {diff.quantize(q)})")
        if diff > TOL_PORTAL:
            self.error(row, field, msg)
        else:
            self.warn(row, field, msg + " - within the portal's Rs 1 tolerance")


def _compare_any(r: "_Reporter", row, field, candidates, actual: Decimal, what: str):
    """Grade against whichever legitimate total is closest to what the sheet says."""
    best = min(candidates, key=lambda c: abs(c - actual))
    r.compare(row, field, best, actual, what)


def validate(inv: Invoice, issues: List[Issue], today: date = None) -> None:
    today = today or datetime.now().date()
    r = _Reporter(inv, issues)
    h = inv.header
    first_row = inv.excel_rows[0]

    # -- document number --------------------------------------------------------------
    if not _DOCNO_RE.match(inv.doc_no):
        why = ("must not start with 0, / or -" if inv.doc_no[:1] in "0/-" else
               "may only contain letters, digits, / and -, up to 16 characters")
        r.error(first_row, "Document Number", f"'{inv.doc_no}' {why}")

    # -- date ----------------------------------------------------------------------------
    if h.get("doc_date"):
        d = datetime.strptime(h["doc_date"], "%d/%m/%Y").date()
        if d < date(*C.MIN_DOC_DATE):
            r.error(first_row, "Document Date (DD/MM/YYYY)", f"{h['doc_date']} is before 01/10/2020")
        elif d > today:
            r.warn(first_row, "Document Date (DD/MM/YYYY)",
                   f"{h['doc_date']} is in the future - the portal rejects future-dated invoices")

    # -- supply type ---------------------------------------------------------------------
    sup = h.get("sup_type")
    is_sez, is_export, is_wop = sup in SEZ_TYPES, sup in EXPORT_TYPES, sup in WOP_TYPES
    is_rcm, is_rcmimp = sup in RCM_TYPES, sup == "RCMIMP"
    force_igst = is_sez or is_export or is_rcmimp       # SEZ, exports and imports of services are always inter-state
    if is_rcm:
        if h.get("rev_charge") != "Y":
            r.error(first_row, "Reverse Charge", f"{sup} is a reverse-charge document - Reverse Charge must be Yes")
        if h.get("doc_date"):
            if datetime.strptime(h["doc_date"], "%d/%m/%Y").date() < date(*C.RCM_FIRST_DATE):
                r.error(first_row, "Document Date (DD/MM/YYYY)",
                        f"{sup} documents are accepted only from 15/12/2026 - {h['doc_date']} is too early")
    elif h.get("rev_charge") == "Y" and sup and sup != "B2B" and not is_sez:
        r.error(first_row, "Reverse Charge", f"Reverse Charge = Yes is allowed only for B2B, SEZ and RCM invoices, "
                                             f"not {sup}")

    # -- buyer ------------------------------------------------------------------------
    gstin = h.get("gstin")
    _check_seller(r, h, first_row, sup, is_rcm, is_rcmimp)
    if gstin == "URP":
        if not is_export:
            r.error(first_row, "Buyer GSTIN", f"'URP' (unregistered buyer) is only for exports (EXPWP / EXPWOP), "
                                              f"not {sup}")
        if h.get("state_code") not in (None, "96"):
            r.error(first_row, "Buyer State", "for an export the Buyer State must be OTHER COUNTRIES (code 96)")
        if h.get("pin") != 999999:
            r.error(first_row, "Buyer Pin Code", "for an export the PIN code must be 999999")
    elif gstin and is_export:
        r.error(first_row, "Buyer GSTIN", f"for {sup} (export) the Buyer GSTIN must be URP")
    elif gstin:
        if not _GSTIN_RE.match(gstin):
            r.error(first_row, "Buyer GSTIN", f"'{gstin}' is not a valid 15-character GSTIN")
        else:
            if gstin[:2] not in VALID_STATE_CODES:
                r.error(first_row, "Buyer GSTIN", f"state code '{gstin[:2]}' does not exist")
            elif h.get("state_code") and gstin[:2] != h["state_code"]:
                r.error(first_row, "Buyer State",
                        f"State is '{h['state_name'].title()}' (code {h['state_code']}) but the GSTIN "
                        f"starts with {gstin[:2]} - they must match")
            if not gstin_check_digit_ok(gstin):
                r.warn(first_row, "Buyer GSTIN", f"'{gstin}' fails the GSTIN check-digit test - possible typo")
        pos_name = h.get("pos_name")
        if pos_name and gstin[:2] in VALID_STATE_CODES and state_code_of(pos_name) not in (None, gstin[:2]):
            r.warn(first_row, "Buyer POS",
                   f"Buyer POS column says '{pos_name.title()}' but Pos in the JSON is taken from the "
                   f"GSTIN ({gstin[:2]})")

    for key, label, lo, hi in (("name", "Buyer Legal Name", 3, 100), ("addr1", "Buyer Addr1", 1, 100),
                               ("addr2", "Buyer Addr2", 3, 100), ("loc", "Buyer Location", 3, 100)):
        val = h.get(key)
        if val is None:
            continue
        if not lo <= len(val) <= hi:
            r.error(first_row, label, f"'{val[:40]}' has {len(val)} character(s) - the portal needs {lo} to {hi}")
        _text_checks(r, first_row, label, val)

    # -- intra / inter state ----------------------------------------------------------------
    # the seller's state versus the place of supply decides CGST+SGST (same state) or IGST (different state)
    s_state, pos = h["seller"].get("state_code"), h.get("pos")
    intra = bool(s_state) and bool(pos) and s_state == pos and not force_igst
    same_state_msg = f"the seller's state and the place of supply are the same ({s_state})"
    other_state_msg = f"the seller's state ({s_state}) and the place of supply ({pos}) differ"

    # -- items ----------------------------------------------------------------------------------
    sums = {k: D0 for k in ("AssAmt", "IgstAmt", "CgstAmt", "SgstAmt", "OthChrg", "TotItemVal")}
    for it in inv.items:
        row = it["_row"]
        _text_checks(r, row, "Product Description", it.get("PrdDesc") or "")
        if it.get("PrdDesc") and len(it["PrdDesc"]) > 300:
            r.error(row, "Product Description", "is longer than 300 characters")
        hsn, is_serv = it.get("HsnCd"), it.get("IsServc")
        if hsn and is_serv:
            if is_serv == "Y" and not hsn.startswith("99"):
                r.error(row, "HSN code", f"Is_Service is Yes, but HSN {hsn} is a goods code - service codes "
                                         "start with 99")
            elif is_serv == "N" and hsn.startswith("99"):
                r.error(row, "Is_Service", f"HSN {hsn} is a service code (starts with 99) but Is_Service is No")
        if is_rcmimp and is_serv == "N":                     # (a goods HSN with Is_Service = Yes is reported above)
            r.error(row, "Is_Service", "RCMIMP is an import of SERVICES - Is_Service must be Yes with a service HSN "
                                       "(starting with 99)")
        need = ("Qty", "UnitPrice", "TotAmt", "AssAmt", "GstRt", "TotItemVal")
        if any(it.get(k) is None for k in need):
            continue                                         # builder already reported the cause
        qty, up, gross, ass, rate = it["Qty"], it["UnitPrice"], it["TotAmt"], it["AssAmt"], it["GstRt"]
        igst, cgst, sgst, oth, tot = it["IgstAmt"], it["CgstAmt"], it["SgstAmt"], it["OthChrg"], it["TotItemVal"]

        if qty < 0 or up < 0 or gross < 0 or ass < 0:
            r.error(row, "Quantity / Amounts", "negative amounts are not allowed on a tax invoice")
        if float(rate) not in KNOWN_GST_RATES:
            r.warn(row, "GST Rate (%)", f"{_pct(rate)}% is not in the portal's known GST rate list")

        r.compare(row, "Gross Amount", qty * up, gross, "Quantity × Unit Price")
        r.compare(row, "Taxable Value", gross, ass, "Taxable value should equal Gross Amount (no discount)")

        if intra:
            if igst != D0:
                r.error(row, "Igst Amt (Rs)", f"{same_state_msg} - GST must be CGST + SGST, not IGST")
            half = (ass * rate / Decimal(200))
            r.compare(row, "Cgst Amt (Rs)", half, cgst, f"CGST at {_pct(rate / 2)}%")
            r.compare(row, "Sgst Amt(Rs)", half, sgst, f"SGST at {_pct(rate / 2)}%")
        else:
            if cgst != D0 or sgst != D0:
                r.error(row, "Cgst Amt (Rs) / Sgst Amt(Rs)",
                        f"{sup} supplies are always inter-state - IGST only" if force_igst else
                        f"{other_state_msg} - use IGST only, not CGST/SGST")
            if not (is_wop and igst == D0):             # "without payment of tax": IGST 0 is accepted
                r.compare(row, "Igst Amt (Rs)", ass * rate / Decimal(100), igst, f"IGST at {_pct(rate)}%")

        rnd = inv.totals["RndOffAmt"] if len(inv.items) == 1 else D0   # single line: Item Total carries the round-off
        with_tax = ass + igst + cgst + sgst + oth + rnd
        if sup == "EXPWP" or h.get("rev_charge") == "Y":
            # template: for export-with-payment and reverse charge the item total may include OR exclude the tax
            _compare_any(r, row, "Item Total", [with_tax, ass + oth + rnd], tot, "Taxable + (GST) + Other Charges")
        else:
            r.compare(row, "Item Total", with_tax, tot, "Taxable + GST + Other Charges" +
                      (" + Round off" if rnd else ""))
        for k in sums:
            sums[k] += it[k]

    # -- invoice totals ------------------------------------------------------------------------
    t, p = inv.totals, inv.provided_totals
    for key, label, calc in (("AssVal", "Total Taxable Value", sums["AssAmt"]),
                             ("IgstVal", "Igst Amt", sums["IgstAmt"]),
                             ("CgstVal", "Cgst Amt", sums["CgstAmt"]),
                             ("SgstVal", "Sgst Amt", sums["SgstAmt"])):
        if p.get({"AssVal": "ass_val", "IgstVal": "igst_val", "CgstVal": "cgst_val",
                  "SgstVal": "sgst_val"}[key]) is not None:
            r.compare(first_row, label, calc, t[key], f"{label} vs sum of the items")

    expected_total = (t["AssVal"] + t["IgstVal"] + t["CgstVal"] + t["SgstVal"]
                      + sums["OthChrg"] + t["OthChrg"] + t["RndOffAmt"])
    if sup == "EXPWP" or h.get("rev_charge") == "Y":
        tax_part = t["IgstVal"] + t["CgstVal"] + t["SgstVal"]
        _compare_any(r, first_row, "Total Invoice value", [expected_total, expected_total - tax_part],
                     t["TotInvVal"], "Taxable + (GST) + Other Charges + Round off")
    else:
        r.compare(first_row, "Total Invoice value", expected_total, t["TotInvVal"],
                  "Taxable + GST + Other Charges + Round off")
    if inv.items and all(i.get("TotItemVal") is not None for i in inv.items):
        r.compare(first_row, "Total Invoice value", sums["TotItemVal"], t["TotInvVal"],
                  "Sum of Item Totals")
    if abs(t["RndOffAmt"]) > Decimal("1"):
        r.warn(first_row, "Round off", f"round-off of {t['RndOffAmt']} is unusually large")


_EMAIL_RE = re.compile(r"^[a-zA-Z0-9+_.-]+@[a-zA-Z0-9.-]+$")       # the portal schema's e-mail pattern


def _check_seller(r: "_Reporter", h: dict, row: int, sup, is_rcm: bool, is_rcmimp: bool) -> None:
    """Checks on the seller block (the Seller columns of the sheet, or Travelogy's fixed details)."""
    s = h.get("seller") or {}
    gstin, state, pin = s.get("gstin"), s.get("state_code"), s.get("pin")
    if is_rcm:
        if gstin != "URP":
            r.error(row, "Seller GSTIN", f"for {sup} the supplier is unregistered - Seller GSTIN must be URP")
        if is_rcmimp:
            if state not in (None, "96"):
                r.error(row, "Seller State", "for RCMIMP the supplier is outside India - the state code must be 96")
            if pin != 999999:
                r.error(row, "Seller Pin Code", "for RCMIMP the PIN code must be 999999")
        elif state == "96":
            r.error(row, "Seller State", "for RCMDOM the supplier is in India - state code 96 is only for RCMIMP")
    elif gstin == "URP":
        r.error(row, "Seller GSTIN", "URP is only for RCMDOM / RCMIMP (unregistered supplier)")
    elif gstin:
        if not _GSTIN_RE.match(gstin):
            r.error(row, "Seller GSTIN", f"'{gstin}' is not a valid 15-character GSTIN")
        else:
            if state and gstin[:2] != state:
                r.error(row, "Seller State", f"state code {state} does not match the Seller GSTIN, which starts "
                                             f"with {gstin[:2]}")
            if not gstin_check_digit_ok(gstin):
                r.warn(row, "Seller GSTIN", f"'{gstin}' fails the GSTIN check-digit test - possible typo")
    if not s.get("from_sheet"):
        return
    for key, label, lo, hi in (("name", "Seller Legal Name", 3, 100), ("trade", "Trade Name", 3, 100),
                               ("addr1", "Seller Addr1", 1, 100), ("addr2", "Seller Addr2", 3, 100),
                               ("loc", "Seller Location", 3, 50)):
        val = s.get(key)
        if val is None:
            continue
        if not lo <= len(val) <= hi:
            r.error(row, label, f"'{val[:40]}' has {len(val)} character(s) - the portal needs {lo} to {hi}")
        _text_checks(r, row, label, val)
    phone, email = s.get("phone"), s.get("email")
    if phone and not re.fullmatch(r"\d{6,12}", phone):
        r.error(row, "Phone No", f"'{phone}' must be 6 to 12 digits")
    if email and not (_EMAIL_RE.match(email) and 6 <= len(email) <= 100):
        r.error(row, "Email Id", f"'{email}' is not a valid e-mail address")


_BAD_CHARS = ('"', "\\")


def _pct(d: Decimal) -> str:
    return format(d.normalize(), "f")


def _text_checks(r: _Reporter, row, label, text: str):
    if any(c in text for c in _BAD_CHARS):
        r.error(row, label, 'contains a double quote (") or back-slash (\\), which the portal does not allow')
    if any(ord(c) > 126 or ord(c) < 32 for c in text):
        r.warn(row, label, "contains special/non-English characters - check it uploads cleanly")
