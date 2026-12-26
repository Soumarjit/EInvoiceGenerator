"""Serialises invoices to JSON text laid out exactly like the accounts team's
reference file (CRLF line endings, same key order, same indentation, same number
formatting), and writes the files safely.

The text is produced by hand instead of json.dumps because the reference layout is
very specific and the output has to be byte-for-byte comparable with it.
"""
from __future__ import annotations

import json
import os
from decimal import Decimal
from typing import Iterable, List, Optional

from . import constants as C
from .models import Invoice

NL = "\r\n"
IND_BLOCK = " " * 15       # fields inside TranDtls / DocDtls / SellerDtls / ...
IND_ITEMLIST = " " * 25    # the "ItemList" line
IND_ITEM = " " * 32        # fields inside an item
IND_ITEM_CLOSE = " " * 30  # closing brace / bracket of the item list


def fmt_num(d) -> str:
    """142.44 -> '142.44', 14358.00 -> '14358', 0 -> '0' (no exponent, no trailing zeros)."""
    if isinstance(d, int):
        return str(d)
    d = Decimal(d)
    if d == d.to_integral_value():
        return str(int(d))
    text = format(d.normalize(), "f")
    return text


def _val(v) -> str:
    if v is None:
        return "null"
    if isinstance(v, bool):
        return "true" if v else "false"
    if isinstance(v, (int, Decimal)):
        return fmt_num(v)
    return json.dumps(v, ensure_ascii=False)


def _block(name: str, pairs, indent: str) -> str:
    lines = [f'{indent}"{k}":{_val(v)}' for k, v in pairs]
    return f'"{name}":{{{NL}' + f",{NL}".join(lines) + f"{NL}}}"


def invoice_payload(inv: Invoice) -> dict:
    """Ordered dict-of-lists describing one invoice exactly as it appears in the JSON."""
    h, t = inv.header, inv.totals
    zero = 0
    sl = h["seller"]
    seller = [("Gstin", sl["gstin"]), ("LglNm", sl["name"]), ("TrdNm", sl["trade"]), ("Addr1", sl["addr1"]),
              ("Addr2", sl["addr2"]), ("Loc", sl["loc"]), ("Pin", sl["pin"]), ("Stcd", sl["state_code"]),
              ("Ph", sl["phone"]), ("Em", sl["email"])]
    buyer = [("Gstin", h["gstin"]), ("LglNm", h["name"]), ("TrdNm", None),
             ("Pos", h["pos"]), ("Addr1", h["addr1"]), ("Addr2", h["addr2"]),
             ("Loc", h["loc"]), ("Pin", h["pin"]), ("Stcd", h["state_code"]),
             ("Ph", None), ("Em", None)]
    return {
        "TranDtls": [("TaxSch", C.TAX_SCHEME), ("SupTyp", h["sup_type"]),
                     ("IgstOnIntra", C.IGST_ON_INTRA), ("RegRev", h["rev_charge"]),
                     ("EcmGstin", C.ECOM_GSTIN)],
        "DocDtls": [("Typ", h["doc_type"]), ("No", inv.doc_no), ("Dt", h["doc_date"])],
        "SellerDtls": seller,
        "BuyerDtls": buyer,
        "ValDtls": [("AssVal", t["AssVal"]), ("IgstVal", t["IgstVal"]), ("CgstVal", t["CgstVal"]),
                    ("SgstVal", t["SgstVal"]), ("CesVal", zero), ("StCesVal", zero),
                    ("Discount", zero), ("OthChrg", t["OthChrg"]), ("RndOffAmt", t["RndOffAmt"]),
                    ("TotInvVal", t["TotInvVal"])],
        "ItemList": [
            [("SlNo", it["SlNo"]), ("PrdDesc", it["PrdDesc"]), ("IsServc", it["IsServc"]),
             ("HsnCd", it["HsnCd"]), ("Qty", it["Qty"]), ("Unit", it["Unit"]),
             ("UnitPrice", it["UnitPrice"]), ("TotAmt", it["TotAmt"]), ("Discount", zero),
             ("PreTaxVal", zero), ("AssAmt", it["AssAmt"]), ("GstRt", it["GstRt"]),
             ("IgstAmt", it["IgstAmt"]), ("CgstAmt", it["CgstAmt"]), ("SgstAmt", it["SgstAmt"]),
             ("CesRt", zero), ("CesAmt", zero), ("CesNonAdvlAmt", zero), ("StateCesRt", zero),
             ("StateCesAmt", zero), ("StateCesNonAdvlAmt", zero), ("OthChrg", it["OthChrg"]),
             ("TotItemVal", it["TotItemVal"])]
            for it in inv.items
        ],
    }


def invoice_text(inv: Invoice, last_in_file: bool = False) -> str:
    p = invoice_payload(inv)
    parts = [f'"Version":"{C.SCHEMA_VERSION}"']
    for name in ("TranDtls", "DocDtls", "SellerDtls", "BuyerDtls", "ValDtls"):
        parts.append(_block(name, p[name], IND_BLOCK))
    item_texts = []
    for pairs in p["ItemList"]:
        body = f",{NL}".join(f'{IND_ITEM}"{k}":{_val(v)}' for k, v in pairs)
        item_texts.append(body)
    first = f'{IND_ITEMLIST}"ItemList":[{{{NL}' + item_texts[0] + f"{NL}{IND_ITEM_CLOSE}}}"
    for body in item_texts[1:]:
        first += f",{NL}{IND_ITEM_CLOSE}{{{NL}" + body + f"{NL}{IND_ITEM_CLOSE}}}"
    parts.append(first + f"{NL}{IND_ITEM_CLOSE}]")
    closing = (IND_BLOCK if last_in_file else "") + "}"
    return "{" + NL + f",{NL}".join(parts) + NL + closing


def build_file_text(invoices: List[Invoice]) -> str:
    body = f",{NL}".join(invoice_text(inv, last_in_file=(i == len(invoices) - 1))
                         for i, inv in enumerate(invoices))
    return "[" + NL + body + NL + "]" + NL


def split_by_size(invoices: List[Invoice], max_bytes: Optional[int]) -> List[List[Invoice]]:
    """Group invoices into chunks whose JSON file would stay under max_bytes."""
    if not max_bytes:
        return [invoices]
    chunks, current, size = [], [], 8
    for inv in invoices:
        n = len(invoice_text(inv).encode("utf-8")) + 4
        if current and size + n > max_bytes:
            chunks.append(current)
            current, size = [], 8
        current.append(inv)
        size += n
    if current:
        chunks.append(current)
    return chunks


def _target_paths(out_dir: str, base_name: str, n_chunks: int) -> List[str]:
    if n_chunks == 1:
        return [os.path.join(out_dir, base_name + ".json")]
    return [os.path.join(out_dir, f"{base_name}_part{n}.json") for n in range(1, n_chunks + 1)]


def write_json_files(invoices: List[Invoice], out_dir: str, base_name: str,
                     max_mb: Optional[float], avoid_overwrite: bool = False) -> List[str]:
    """Write one file, or several '<name>_part1.json' ... when the size limit is exceeded.

    avoid_overwrite=True never replaces an existing file: '<name>_2.json', '_3' ... is used instead.
    """
    os.makedirs(out_dir, exist_ok=True)
    max_bytes = int(max_mb * 1024 * 1024) if max_mb else None
    chunks = split_by_size(invoices, max_bytes)
    if avoid_overwrite:
        k, name = 1, base_name
        while any(os.path.exists(p) for p in _target_paths(out_dir, name, len(chunks))):
            k += 1
            name = f"{base_name}_{k}"
        base_name = name
    paths = []
    for n, (chunk, path) in enumerate(zip(chunks, _target_paths(out_dir, base_name, len(chunks))), start=1):
        text = build_file_text(chunk)
        tmp = path + ".tmp"
        with open(tmp, "w", encoding="utf-8", newline="") as fh:     # newline="" keeps our CRLF
            fh.write(text)
        os.replace(tmp, path)                                         # never leaves a half-written file
        paths.append(path)
    return paths
