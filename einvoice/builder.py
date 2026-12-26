"""Turns raw Excel rows into clean `Invoice` objects.

Responsibilities (and nothing else):
  * group rows that share a Document Number into one invoice (multi-line support)
  * convert text/numbers/dates into the exact types the JSON needs
  * translate full names to codes (Yes->Y, OTHERS->OTH, Tax Invoice->INV ...)
  * derive Pos / Stcd from the GSTIN / state name
  * report anything unreadable as an Issue

Business-rule checks (tax maths, GSTIN check digit ...) are in validator.py.
"""
from __future__ import annotations

import re
from datetime import date, datetime
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
from typing import Dict, List, Optional

from . import constants as C
from .masters import (DOC_TYPE_NAMES, NO_VALUES, RCM_TYPES, SUPPLY_TYPES, UNIT_CODES, VALID_UNIT_CODES,
                      YES_VALUES, state_code_of)
from .models import ERROR, WARNING, Invoice, Issue

D0 = Decimal("0")

# Excel column title to show the user for each canonical field
LABELS = {
    "sup_type": "Supply Type Code", "rev_charge": "Reverse Charge",
    "doc_type": "Document Type", "doc_no": "Document Number",
    "doc_date": "Document Date (DD/MM/YYYY)", "b_gstin": "Buyer GSTIN",
    "b_name": "Buyer Legal Name", "b_pos": "Buyer POS", "b_addr1": "Buyer Addr1",
    "b_addr2": "Buyer Addr2", "b_loc": "Buyer Location", "b_pin": "Buyer Pin Code",
    "b_state": "Buyer State",
    "s_gstin": "Seller GSTIN", "s_name": "Seller Legal Name", "s_trade": "Trade Name", "s_addr1": "Seller Addr1",
    "s_addr2": "Seller Addr2", "s_loc": "Seller Location", "s_pin": "Seller Pin Code", "s_state": "Seller State",
    "s_phone": "Phone No", "s_email": "Email Id", "sl_no": "Sl.No.", "desc": "Product Description",
    "is_service": "Is_Service", "hsn": "HSN code", "qty": "Quantity", "unit": "Unit",
    "unit_price": "Unit Price", "gross": "Gross Amount", "ass_amt": "Taxable Value",
    "gst_rate": "GST Rate (%)", "sgst_amt": "Sgst Amt(Rs)", "cgst_amt": "Cgst Amt (Rs)",
    "igst_amt": "Igst Amt (Rs)", "oth_item": "Other Charges", "tot_item_val": "Item Total",
    "ass_val": "Total Taxable Value", "sgst_val": "Sgst Amt", "cgst_val": "Cgst Amt",
    "igst_val": "Igst Amt", "rnd": "Round off", "tot_inv_val": "Total Invoice value",
    "oth_total": "Other charges (invoice total)",
    "disc_item": "Discount", "pretax": "Pre Tax Value", "ces_rt": "Cess Rate (%)",
    "ces_amt": "Cess Amt Adval (Rs)", "ces_nonadv": "Cess Non Adval Amt (Rs)",
    "stces_rt": "State Cess Rate (%)", "stces_amt": "State Cess Adval Amt (Rs)",
    "stces_nonadv": "State Cess Non-Adval Amt (Rs)", "disc_total": "Discount (invoice total)",
    "ces_val": "Cess Amt", "stces_val": "State Cess Amt",
}

# Columns that the accounts rules say are always 0 -> an unexpected non-zero is reported.
ALWAYS_ZERO = ["disc_item", "pretax", "ces_rt", "ces_amt", "ces_nonadv", "stces_rt",
               "stces_amt", "stces_nonadv", "disc_total", "ces_val", "stces_val"]

SELLER_KEYS = ["s_gstin", "s_name", "s_trade", "s_addr1", "s_addr2", "s_loc", "s_pin", "s_state", "s_phone", "s_email"]

HEADER_COMPARE = ["sup_type", "doc_date", "s_gstin", "s_name", "s_pin", "s_state", "b_gstin", "b_name", "b_addr1", "b_addr2", "b_loc",
                  "b_pin", "b_state"]

_Q2 = Decimal("0.01")
_Q3 = Decimal("0.001")


class _Ctx:
    """Carries the invoice/row being processed so error reporting is one short call."""

    def __init__(self, issues: List[Issue]):
        self.issues = issues
        self.doc_no = ""
        self.row: Optional[int] = None
        self.bad = False

    def error(self, field_key: str, msg: str):
        self.bad = True
        self.issues.append(Issue(ERROR, self.row, self.doc_no, LABELS.get(field_key, field_key), msg))

    def warn(self, field_key: str, msg: str):
        self.issues.append(Issue(WARNING, self.row, self.doc_no, LABELS.get(field_key, field_key), msg))


# ----------------------------------------------------------------------- converters
def as_text(v) -> Optional[str]:
    if v is None:
        return None
    if isinstance(v, bool):
        return str(v).upper()
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    s = str(v).strip()
    return s or None


def to_dec(ctx: _Ctx, key: str, v, places: int = 2, default: Optional[Decimal] = None,
           required: bool = False) -> Optional[Decimal]:
    if v is None or (isinstance(v, str) and not v.strip()):
        if required:
            ctx.error(key, "is empty")
            return None
        return default
    try:
        if isinstance(v, bool):
            raise InvalidOperation
        if isinstance(v, (int, float)):
            d = Decimal(repr(v)) if isinstance(v, float) else Decimal(v)
        else:
            cleaned = str(v).replace(",", "").replace("₹", "").replace(" ", "").strip()
            d = Decimal(cleaned)
        if not d.is_finite():
            raise InvalidOperation
    except (InvalidOperation, ValueError):
        ctx.error(key, f"'{v}' is not a valid number")
        return None
    return d.quantize(_Q3 if places == 3 else _Q2, rounding=ROUND_HALF_UP)


def parse_date(ctx: _Ctx, v) -> Optional[str]:
    d: Optional[date] = None
    if isinstance(v, datetime):
        d = v.date()
    elif isinstance(v, date):
        d = v
    elif isinstance(v, (int, float)) and not isinstance(v, bool) and 20000 < float(v) < 80000:
        from openpyxl.utils.datetime import from_excel
        d = from_excel(v).date()
    elif isinstance(v, str):
        s = v.strip()
        for pat, fmt in ((r"^\d{1,2}[/\-.]\d{1,2}[/\-.]\d{4}$", "dmy"), (r"^\d{4}-\d{2}-\d{2}", "ymd")):
            if re.match(pat, s):
                try:
                    if fmt == "dmy":
                        dd, mm, yy = re.split(r"[/\-.]", s)
                        d = date(int(yy), int(mm), int(dd))
                    else:
                        d = date.fromisoformat(s[:10])
                except ValueError:
                    d = None
                break
    if d is None:
        ctx.error("doc_date", f"'{v}' is not a valid date (expected DD/MM/YYYY)")
        return None
    return d.strftime("%d/%m/%Y")


def _yes_no(ctx: _Ctx, key: str, v) -> Optional[str]:
    s = (as_text(v) or "").upper()
    if s in YES_VALUES:
        return "Y"
    if s in NO_VALUES:
        return "N"
    ctx.error(key, f"'{v}' must be Yes or No")
    return None


# ------------------------------------------------------------------------- builder
def build_invoices(rows: List[dict], issues: List[Issue]) -> List[Invoice]:
    """Group rows by Document Number (first-appearance order) and build invoices."""
    ctx = _Ctx(issues)
    groups: Dict[tuple, List[dict]] = {}
    for rec in rows:
        doc_no = as_text(rec.get("doc_no"))
        if not doc_no:
            issues.append(Issue(ERROR, rec["_row"], "", "Document Number",
                                "is empty - this row was skipped"))
            continue
        # an invoice and a credit note may legally share a number, so group by (type, number)
        if "doc_type" in rec:
            raw = (as_text(rec.get("doc_type")) or "")
            key_type = DOC_TYPE_NAMES.get(raw.upper(), "?" + raw.upper())
        else:
            key_type = C.DEFAULT_DOC_TYPE
        # rows of ONE invoice share number, supply type, seller and buyer; if any of those differ, the same
        # number has been used for different invoices (reported below)
        who = (key_type, doc_no, (as_text(rec.get("sup_type")) or "").upper(),
               (as_text(rec.get("s_gstin")) or "").upper(), (as_text(rec.get("b_gstin")) or "").upper())
        groups.setdefault(who, []).append(rec)

    invoices = []
    for key, grp in groups.items():
        invoices.append(_build_one(ctx, key[1], grp))

    # a Document Number must be unique per document type
    by_number: Dict[tuple, List[Invoice]] = {}
    for inv in invoices:
        by_number.setdefault((inv.header.get("doc_type"), inv.header["seller"].get("gstin"), inv.doc_no),
                             []).append(inv)
    for (_t, _seller, number), same in by_number.items():
        if len(same) > 1:
            rows = ", ".join(str(i.excel_rows[0]) for i in same)
            for inv in same:
                inv.has_error = True
                issues.append(Issue(ERROR, inv.excel_rows[0], number, "Document Number",
                                    f"is used for {len(same)} different invoices of the same seller (Excel rows {rows}) "
                                    "- every invoice needs its own number"))
    return invoices


def _build_one(ctx: _Ctx, doc_no: str, grp: List[dict]) -> Invoice:
    ctx.doc_no, ctx.bad = doc_no, False
    first = grp[0]
    ctx.row = first["_row"]
    inv = Invoice(doc_no=doc_no, excel_rows=[r["_row"] for r in grp])

    # ---- supply type: B2B / SEZWP / SEZWOP / EXPWP / EXPWOP / DEXP ------------------------
    h: Dict[str, object] = {}
    if "sup_type" in first:
        sup = (as_text(first.get("sup_type")) or "").upper()
        if not sup:
            ctx.error("sup_type", "is empty - use B2B, SEZWP, SEZWOP, EXPWP, EXPWOP, DEXP, RCMDOM or RCMIMP")
            h["sup_type"] = None
        elif sup not in SUPPLY_TYPES:
            ctx.error("sup_type", f"'{sup}' is not supported - use B2B, SEZWP, SEZWOP, EXPWP, EXPWOP, DEXP, RCMDOM or RCMIMP")
            h["sup_type"] = None
        else:
            h["sup_type"] = sup
    else:
        h["sup_type"] = C.DEFAULT_SUPPLY_TYPE

    # ---- document type: Tax Invoice / Credit Note / Debit Note ---------------------
    if "doc_type" in first:
        dt = as_text(first.get("doc_type"))
        if not dt:
            h["doc_type"] = None
            ctx.error("doc_type", "is empty - use Tax Invoice or Credit Note")
        else:
            h["doc_type"] = DOC_TYPE_NAMES.get(dt.upper())
            if h["doc_type"] is None:
                ctx.error("doc_type", f"'{dt}' is not supported - use Tax Invoice, Credit Note or Debit Note")
    else:
        h["doc_type"] = C.DEFAULT_DOC_TYPE

    # ---- reverse charge: Yes -> Y, No / blank -> N -------------------------------------
    # RCMDOM / RCMIMP are reverse-charge documents by definition, so a blank cell means Yes for them
    default_rev = "Y" if h["sup_type"] in RCM_TYPES else C.DEFAULT_REVERSE_CHARGE
    h["rev_charge"] = default_rev
    rev_values = set()
    for rec in grp:
        raw = as_text(rec.get("rev_charge"))
        if raw is None:
            rev_values.add(default_rev)
            continue
        ctx.row = rec["_row"]
        code = _yes_no(ctx, "rev_charge", raw)
        if code:
            rev_values.add(code)
    ctx.row = first["_row"]
    if len(rev_values) > 1:
        ctx.error("rev_charge", "rows of this invoice disagree (some Yes, some No)")
    elif rev_values:
        h["rev_charge"] = next(iter(rev_values))

    # ---- header (taken from the first row; other rows must agree) ----------------
    h["doc_date"] = parse_date(ctx, first.get("doc_date"))
    gstin = as_text(first.get("b_gstin"))
    h["gstin"] = re.sub(r"\s+", "", gstin).upper() if gstin else None
    if not h["gstin"]:
        ctx.error("b_gstin", "is empty")
    h["name"] = as_text(first.get("b_name"))
    h["addr1"] = as_text(first.get("b_addr1"))
    h["addr2"] = as_text(first.get("b_addr2"))                  # blank -> null
    h["loc"] = as_text(first.get("b_loc"))
    for key, label in (("name", "b_name"), ("addr1", "b_addr1"), ("loc", "b_loc")):
        if not h[key]:
            ctx.error(label, "is empty")

    pin = as_text(first.get("b_pin"))
    if pin and re.fullmatch(r"[1-9]\d{5}", pin):
        h["pin"] = int(pin)
    else:
        h["pin"] = None
        ctx.error("b_pin", f"'{pin or ''}' must be a 6-digit PIN code (not starting with 0)")

    state_name = (as_text(first.get("b_state")) or "").upper()
    state_code = state_code_of(state_name)                    # state name or 2-digit code
    if state_code is None:
        ctx.error("b_state", f"'{state_name.title()}' is not a state code or a recognised state name")
    h["state_code"] = state_code
    h["state_name"] = state_name
    pos_name = (as_text(first.get("b_pos")) or "").upper()
    h["pos_name"] = pos_name
    if h["sup_type"] in RCM_TYPES and pos_name:
        # self-invoice: the place of supply is the "Buyer POS" state
        h["pos"] = state_code_of(pos_name)
        if h["pos"] is None:
            ctx.error("b_pos", f"'{pos_name.title()}' is not a state code or a recognised state name")
    elif h["gstin"] == "URP":
        h["pos"] = "96"                                          # exports: buyer "URP", POS 96 (other countries)
    else:
        h["pos"] = h["gstin"][:2] if h["gstin"] else None        # rule: Pos = first 2 digits of GSTIN

    # same document number on several rows must describe the same buyer/date
    for rec in grp[1:]:
        for f in HEADER_COMPARE:
            a, b = as_text(first.get(f)), as_text(rec.get(f))
            if (a or "").upper() != (b or "").upper():
                ctx.row = rec["_row"]
                ctx.error(f, f"differs from the first row of this invoice ('{a}' vs '{b}')")
        ctx.row = first["_row"]
    h["seller"] = _seller_block(ctx, first, h)
    inv.header = h

    # ---- items --------------------------------------------------------------------
    seen_sl = set()
    for rec in grp:
        ctx.row = rec["_row"]
        inv.items.append(_build_item(ctx, rec, seen_sl))

    # ---- invoice level values -------------------------------------------------------
    ctx.row = first["_row"]
    for f in ALWAYS_ZERO:
        for rec in grp:
            if rec.get(f) is None:
                continue
            ctx.row = rec["_row"]
            val = to_dec(ctx, f, rec.get(f))
            if val is not None and val != D0:
                ctx.error(f, f"has the value {val}, but the accounts rules say this field is always 0 "
                             "in the JSON. Please check the invoice.")
    ctx.row = first["_row"]

    def pick(field_key: str) -> Optional[Decimal]:
        for rec in grp:
            if rec.get(field_key) is not None:
                ctx.row = rec["_row"]
                val = to_dec(ctx, field_key, rec.get(field_key))
                ctx.row = first["_row"]
                return val
        return None

    prov = {k: pick(k) for k in ("ass_val", "igst_val", "cgst_val", "sgst_val",
                                 "oth_total", "rnd", "tot_inv_val")}
    inv.provided_totals = prov
    ok_items = [i for i in inv.items if i.get("_ok", True)]
    tot = {
        "AssVal": prov["ass_val"] if prov["ass_val"] is not None else sum((i["AssAmt"] for i in ok_items if i.get("AssAmt") is not None), D0),
        "IgstVal": prov["igst_val"] if prov["igst_val"] is not None else sum((i["IgstAmt"] for i in ok_items if i.get("IgstAmt") is not None), D0),
        "CgstVal": prov["cgst_val"] if prov["cgst_val"] is not None else sum((i["CgstAmt"] for i in ok_items if i.get("CgstAmt") is not None), D0),
        "SgstVal": prov["sgst_val"] if prov["sgst_val"] is not None else sum((i["SgstAmt"] for i in ok_items if i.get("SgstAmt") is not None), D0),
        "OthChrg": prov["oth_total"] if prov["oth_total"] is not None else D0,
        "RndOffAmt": prov["rnd"] if prov["rnd"] is not None else D0,
    }
    if prov["tot_inv_val"] is None:
        ctx.error("tot_inv_val", "is empty")
        tot["TotInvVal"] = D0
    else:
        tot["TotInvVal"] = prov["tot_inv_val"]
    inv.totals = tot
    inv.has_error = ctx.bad
    return inv


def default_seller() -> Dict[str, object]:
    """Travelogy's fixed seller details (used when the sheet has no Seller columns, or they are blank)."""
    S = C.SELLER
    return {"gstin": S["Gstin"], "name": S["LglNm"], "trade": S["TrdNm"], "addr1": S["Addr1"], "addr2": S["Addr2"],
            "loc": S["Loc"], "pin": S["Pin"], "state_code": S["Stcd"], "phone": S["Ph"], "email": S["Em"],
            "from_sheet": False}


def _seller_state(ctx: _Ctx, raw) -> Optional[str]:
    """Seller State may be a 2-digit code (18, '07', 96) or a state name."""
    text = (as_text(raw) or "").upper()
    if not text:
        ctx.error("s_state", "is empty")
        return None
    code = state_code_of(text)
    if code is None:
        ctx.error("s_state", f"'{text.title()}' is not a state code or a recognised state name")
    return code


def _seller_block(ctx: _Ctx, first: dict, h: Dict[str, object]) -> Dict[str, object]:
    """Seller details for this invoice: from the Seller columns of the sheet when they are filled in,
    otherwise Travelogy's fixed details.  Blank optional cells (Trade Name, Addr2, Phone, Email) become
    null; a blank mandatory cell is reported."""
    ctx.row = first["_row"]
    vals = {k: as_text(first.get(k)) for k in SELLER_KEYS}
    is_rcm = h["sup_type"] in RCM_TYPES
    if not any(vals.values()):
        if is_rcm:
            ctx.error("s_gstin", f"{h['sup_type']} needs the Seller columns filled in - the seller is the "
                                 "unregistered supplier (Seller GSTIN = URP)")
        return default_seller()

    seller: Dict[str, object] = {"from_sheet": True}
    gstin = vals["s_gstin"]
    seller["gstin"] = re.sub(r"\s+", "", gstin).upper() if gstin else None
    if not seller["gstin"]:
        ctx.error("s_gstin", "is empty")
    for key, field in (("name", "s_name"), ("addr1", "s_addr1"), ("loc", "s_loc")):
        seller[key] = vals[field]
        if not vals[field]:
            ctx.error(field, "is empty")
    seller["trade"] = vals["s_trade"]                       # blank -> null
    seller["addr2"] = vals["s_addr2"]                       # blank -> null
    pin = vals["s_pin"]
    if pin and re.fullmatch(r"[1-9]\d{5}", pin):
        seller["pin"] = int(pin)
    else:
        seller["pin"] = None
        ctx.error("s_pin", f"'{pin or ''}' must be a 6-digit PIN code (not starting with 0)")
    seller["state_code"] = _seller_state(ctx, first.get("s_state"))
    phone = vals["s_phone"]
    seller["phone"] = re.sub(r"[\s\-()]", "", phone) if phone else None      # blank -> null
    seller["email"] = vals["s_email"]                                           # blank -> null
    return seller


def _build_item(ctx: _Ctx, rec: dict, seen_sl: set) -> Dict[str, object]:
    it: Dict[str, object] = {"_row": rec["_row"]}

    sl = as_text(rec.get("sl_no"))
    if sl and re.fullmatch(r"\d{1,6}", sl):
        it["SlNo"] = str(int(sl))
        if it["SlNo"] in seen_sl:
            ctx.error("sl_no", f"Sl.No. {sl} is repeated inside this invoice (duplicate row?)")
        seen_sl.add(it["SlNo"])
    else:
        it["SlNo"] = None
        ctx.error("sl_no", f"'{sl or ''}' must be a whole number")

    it["PrdDesc"] = as_text(rec.get("desc"))
    if not it["PrdDesc"]:
        ctx.error("desc", "is empty")
    it["IsServc"] = _yes_no(ctx, "is_service", rec.get("is_service"))

    hsn = as_text(rec.get("hsn"))
    it["HsnCd"] = hsn
    if not hsn or not re.fullmatch(r"\d{4,8}", hsn):
        ctx.error("hsn", f"'{hsn or ''}' must be 4 to 8 digits")

    unit = (as_text(rec.get("unit")) or "").upper()
    code = UNIT_CODES.get(unit) or (unit if unit in VALID_UNIT_CODES else None)
    it["Unit"] = code
    if code is None:
        ctx.error("unit", f"'{unit}' is not a valid unit")

    it["Qty"] = to_dec(ctx, "qty", rec.get("qty"), places=3, required=True)
    it["UnitPrice"] = to_dec(ctx, "unit_price", rec.get("unit_price"), places=3, required=True)
    it["TotAmt"] = to_dec(ctx, "gross", rec.get("gross"), required=True)
    it["AssAmt"] = to_dec(ctx, "ass_amt", rec.get("ass_amt"), required=True)
    it["GstRt"] = to_dec(ctx, "gst_rate", rec.get("gst_rate"), required=True)
    it["IgstAmt"] = to_dec(ctx, "igst_amt", rec.get("igst_amt"), default=D0)
    it["CgstAmt"] = to_dec(ctx, "cgst_amt", rec.get("cgst_amt"), default=D0)
    it["SgstAmt"] = to_dec(ctx, "sgst_amt", rec.get("sgst_amt"), default=D0)
    it["OthChrg"] = to_dec(ctx, "oth_item", rec.get("oth_item"), default=D0)
    it["TotItemVal"] = to_dec(ctx, "tot_item_val", rec.get("tot_item_val"), required=True)
    return it
