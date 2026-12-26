"""Run with:   python -m unittest discover -s tests -v"""
import json
import os
import shutil
import sys
import tempfile
import threading
import time
import unittest

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

from openpyxl import Workbook, load_workbook   # noqa: E402

from einvoice.engine import generate           # noqa: E402
from einvoice.models import ERROR              # noqa: E402
from einvoice.validator import gstin_check_digit_ok  # noqa: E402

FIX = os.path.join(os.path.dirname(__file__), "fixtures")
ACCOUNTS = os.path.join(FIX, "accounts_input.xlsx")
TEMPLATE = os.path.join(FIX, "template_sample.xlsm")
EXPECTED = os.path.join(FIX, "sample_expected.json")


def _load(path):
    with open(path, encoding="utf-8") as fh:
        return json.load(fh)


def _read(path):
    with open(path, "rb") as fh:
        return fh.read()


def load_rows():
    ws = load_workbook(ACCOUNTS, data_only=True)["Sheet1"]
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    return rows[0], rows[1:]


def save_sheet(path, header, rows):
    wb = Workbook()
    ws = wb.active
    ws.append(header)
    for r in rows:
        ws.append(r)
    wb.save(path)


class EngineTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def run_rows(self, header, rows, **kw):
        p = os.path.join(self.tmp, "in.xlsx")
        save_sheet(p, header, rows)
        return generate(p, self.tmp, base_name="out", **kw)

    # ---- the key guarantee: identical to the reference file -------------------------
    def test_output_is_byte_identical_to_reference(self):
        res = generate(TEMPLATE, self.tmp, base_name="t")
        self.assertTrue(res.ok, res.fatal_error)
        self.assertEqual(res.issues, [])
        self.assertEqual(_read(res.output_files[0]), _read(EXPECTED))

    def test_real_accounts_sheet_is_clean(self):
        res = generate(ACCOUNTS, self.tmp, base_name="a")
        self.assertTrue(res.ok)
        self.assertEqual((res.invoices_total, res.invoices_written, res.errors, res.warnings), (198, 198, 0, 0))
        data = _load(res.output_files[0])
        self.assertEqual(len(data), 198)
        # constants
        for inv in data:
            self.assertEqual(inv["TranDtls"], {"TaxSch": "GST", "SupTyp": "B2B", "IgstOnIntra": "N",
                                               "RegRev": "N", "EcmGstin": None})
            self.assertEqual(inv["DocDtls"]["Typ"], "INV")
            b = inv["BuyerDtls"]
            self.assertEqual(b["Pos"], b["Gstin"][:2])
            self.assertIsNone(b["TrdNm"]); self.assertIsNone(b["Ph"]); self.assertIsNone(b["Em"])
            it = inv["ItemList"][0]
            self.assertEqual((it["IsServc"], it["Unit"], it["SlNo"]), ("Y", "OTH", "1"))
            for k in ("Discount", "PreTaxVal", "CesRt", "CesAmt", "CesNonAdvlAmt", "StateCesRt",
                      "StateCesAmt", "StateCesNonAdvlAmt"):
                self.assertEqual(it[k], 0)
        # the one Assam buyer keeps its CGST/SGST
        assam = [i for i in data if i["BuyerDtls"]["Gstin"].startswith("18")]
        self.assertEqual(len(assam), 1)
        self.assertEqual((assam[0]["ItemList"][0]["CgstAmt"], assam[0]["ItemList"][0]["SgstAmt"],
                          assam[0]["ItemList"][0]["IgstAmt"]), (22.5, 22.5, 0))
        self.assertEqual((assam[0]["ValDtls"]["CgstVal"], assam[0]["ValDtls"]["SgstVal"],
                          assam[0]["ValDtls"]["IgstVal"]), (22.5, 22.5, 0))
        self.assertIsNone(assam[0]["BuyerDtls"]["Addr2"])        # blank Addr2 -> null

    def test_summary_totals_match_excel_columns(self):
        from decimal import Decimal
        header, rows = load_rows()
        col = lambda name: sum((Decimal(str(r[header.index(name)])) for r in rows), Decimal("0"))
        res = generate(ACCOUNTS, self.tmp, base_name="s")
        self.assertEqual(res.sgst_total, col("Sgst Amt"))
        self.assertEqual(res.cgst_total, col("Cgst Amt"))
        self.assertEqual(res.igst_total, col("Igst Amt"))
        self.assertEqual(res.other_charges_total, col("Other Charges"))
        self.assertEqual(res.round_off_total, col("Round off"))
        self.assertEqual(res.taxable_value, col("Total Taxable Value"))
        self.assertEqual(res.invoice_value, col("Total Invoice value"))
        print("\n   SGST", res.sgst_total, "CGST", res.cgst_total, "IGST", res.igst_total,
              "Other", res.other_charges_total, "Round", res.round_off_total)

    # ---- credit notes, reverse charge, Is_Service ---------------------------------------
    def test_credit_note_file_is_byte_identical_to_reference(self):
        res = generate(os.path.join(FIX, "crn_input.xlsx"), self.tmp, base_name="c")
        self.assertTrue(res.ok, res.fatal_error)
        self.assertEqual(res.issues, [])
        self.assertEqual(_read(res.output_files[0]), _read(os.path.join(FIX, "crn_expected.json")))
        self.assertEqual(list(res.summaries), ["CRN"])

    def test_default_file_name_and_no_overwrite(self):
        crn = os.path.join(FIX, "crn_input.xlsx")
        a = generate(crn, self.tmp)
        b = generate(crn, self.tmp)
        self.assertEqual(os.path.basename(a.output_files[0]),
                         "E-INVOICE_V1_JSON_CRN_01-08-2026_TO_15-08-2026.json")
        self.assertEqual(os.path.basename(b.output_files[0]),
                         "E-INVOICE_V1_JSON_CRN_01-08-2026_TO_15-08-2026_2.json")

    def _mixed_rows(self):
        header, rows = load_rows()
        k = header.index("Document Type")
        for r in rows[:5]:
            r[k] = "Credit Note"
        return header, rows

    def test_mixed_invoices_and_credit_notes_go_to_separate_files(self):
        header, rows = self._mixed_rows()
        res = self.run_rows(header, rows)
        self.assertTrue(res.ok, [i.message for i in res.issues if i.severity == ERROR])
        self.assertEqual(len(res.output_files), 2)
        self.assertEqual((res.summaries["INV"].documents, res.summaries["CRN"].documents), (193, 5))
        types = {os.path.basename(f)[:-5].rsplit("_", 1)[1]: _load(f) for f in res.output_files}
        self.assertEqual({x["DocDtls"]["Typ"] for x in types["INV"]}, {"INV"})
        self.assertEqual({x["DocDtls"]["Typ"] for x in types["CRN"]}, {"CRN"})
        single = self.run_rows(header, rows, separate_by_type=False)
        self.assertEqual(len(single.output_files), 1)
        self.assertEqual({x["DocDtls"]["Typ"] for x in _load(single.output_files[0])}, {"INV", "CRN"})

    def test_same_number_for_invoice_and_credit_note_is_allowed(self):
        header, rows = load_rows()
        k = header.index("Document Type")
        dup = list(rows[0]); dup[k] = "Credit Note"
        res = self.run_rows(header, rows + [dup])
        self.assertTrue(res.ok)
        self.assertEqual(res.invoices_written, 199)

    def test_missing_document_type_column_defaults_to_invoice(self):
        header, rows = load_rows()
        k = header.index("Document Type")
        header = header[:k] + header[k + 1:]
        rows = [r[:k] + r[k + 1:] for r in rows]
        res = self.run_rows(header, rows)
        self.assertTrue(res.ok)
        self.assertEqual(list(res.summaries), ["INV"])

    def test_reverse_charge_yes_no_blank(self):
        header, rows = load_rows()
        k = header.index("Reverse Charge")
        rows[0][k] = "Yes"; rows[1][k] = "No"; rows[2][k] = None; rows[3][k] = "Y"
        res = self.run_rows(header, rows)
        self.assertTrue(res.ok)
        data = {x["DocDtls"]["No"]: x["TranDtls"]["RegRev"] for x in _load(res.output_files[0])}
        self.assertEqual([data[rows[i][3]] for i in range(4)], ["Y", "N", "N", "Y"])
        rows[4][k] = "Maybe"
        bad = self.run_rows(header, rows)
        self.assertFalse(bad.ok)
        self.assertTrue(any(i.field == "Reverse Charge" for i in bad.issues))

    def test_is_service_yes_and_no(self):
        header, rows = load_rows()
        s, h, u = header.index("Is_Service"), header.index("HSN code"), header.index("Unit")
        rows[0][s] = "No"; rows[0][h] = "8471"; rows[0][u] = "NUMBERS"      # a goods line
        res = self.run_rows(header, rows)
        self.assertTrue(res.ok, [i.message for i in res.issues if i.severity == ERROR])
        item = next(x for x in _load(res.output_files[0]) if x["DocDtls"]["No"] == rows[0][3])["ItemList"][0]
        self.assertEqual((item["IsServc"], item["HsnCd"], item["Unit"]), ("N", "8471", "NOS"))
        # contradictions are errors
        rows[1][s] = "No"                                                    # service HSN 998551, flagged goods
        rows[2][h] = "8471"                                                  # goods HSN, flagged service
        rows[3][s] = "Maybe"
        bad = self.run_rows(header, rows)
        self.assertFalse(bad.ok)
        self.assertEqual(bad.invoices_skipped, 3)

    # ---- supply types: B2B / SEZWP / SEZWOP / EXPWP / EXPWOP / DEXP -------------------------
    def _sup_rows(self):
        header, rows = load_rows()
        H = {h: i for i, h in enumerate(header)}
        non_assam = [r for r in rows if not r[H["Buyer GSTIN"]].startswith("18")]

        def make_wop(r):                         # without payment of tax: IGST 0, totals without tax
            for name in ("Igst Amt (Rs)", "Igst Amt", "Round off"):
                r[H[name]] = 0
            total = r[H["Taxable Value"]] + r[H["Other Charges"]]
            r[H["Item Total"]] = r[H["Total Invoice value"]] = total

        def make_export(r):
            r[H["Buyer GSTIN"]] = "URP"; r[H["Buyer State"]] = "OTHER COUNTRIES"
            r[H["Buyer Pin Code"]] = "999999"; r[H["Buyer POS"]] = "OTHER COUNTRIES"
        return header, H, non_assam, make_wop, make_export

    def _errors(self, res):
        return [(i.field, i.message) for i in res.issues if i.severity == ERROR]

    def test_all_six_supply_types_are_accepted_and_written(self):
        header, H, rows, make_wop, make_export = self._sup_rows()
        s = H["Supply Type code"]
        rows[0][s] = "B2B"
        rows[1][s] = "SEZWP"                                  # IGST charged
        rows[2][s] = "DEXP"
        rows[3][s] = "SEZWOP"; make_wop(rows[3])
        rows[4][s] = "EXPWP"; make_export(rows[4])            # export with payment: IGST charged
        rows[5][s] = "EXPWOP"; make_export(rows[5]); make_wop(rows[5])
        res = self.run_rows(header, rows[:6])
        self.assertTrue(res.ok, self._errors(res))
        data = {x["DocDtls"]["No"]: x for x in _load(res.output_files[0])}
        got = [data[r[H["Document Number"]]]["TranDtls"]["SupTyp"] for r in rows[:6]]
        self.assertEqual(got, ["B2B", "SEZWP", "DEXP", "SEZWOP", "EXPWP", "EXPWOP"])
        for r in rows[4:6]:                                   # exports: URP / 96 / 999999
            b = data[r[H["Document Number"]]]["BuyerDtls"]
            self.assertEqual((b["Gstin"], b["Pos"], b["Stcd"], b["Pin"]), ("URP", "96", "96", 999999))
        wop = data[rows[3][H["Document Number"]]]
        self.assertEqual((wop["ValDtls"]["IgstVal"], wop["ItemList"][0]["IgstAmt"]), (0, 0))

    def test_unknown_or_blank_supply_type_is_an_error(self):
        header, H, rows, *_ = self._sup_rows()
        rows[0][H["Supply Type code"]] = "B2C"
        rows[1][H["Supply Type code"]] = None
        res = self.run_rows(header, rows[:3])
        self.assertEqual(res.invoices_skipped, 2)

    def test_sez_and_export_must_use_igst_even_for_an_assam_buyer(self):
        header, rows = load_rows()
        H = {h: i for i, h in enumerate(header)}
        assam = next(r for r in rows if r[H["Buyer GSTIN"]].startswith("18"))     # CGST+SGST 22.5 each
        assam[H["Supply Type code"]] = "SEZWP"
        bad = self.run_rows(header, [assam])
        self.assertFalse(bad.ok)
        self.assertTrue(any("always inter-state" in m for _f, m in self._errors(bad)))
        for name, v in (("Sgst Amt(Rs)", 0), ("Cgst Amt (Rs)", 0), ("Igst Amt (Rs)", 45),
                        ("Sgst Amt", 0), ("Cgst Amt", 0), ("Igst Amt", 45)):
            assam[H[name]] = v
        good = self.run_rows(header, [assam])
        self.assertTrue(good.ok, self._errors(good))

    def test_wop_with_wrong_igst_is_an_error_but_correct_igst_is_fine(self):
        header, H, rows, make_wop, _ = self._sup_rows()
        r = rows[0]; r[H["Supply Type code"]] = "SEZWOP"
        self.assertTrue(self.run_rows(header, [r]).ok)                        # IGST as charged: accepted
        r[H["Igst Amt (Rs)"]] = 5.0                                           # neither 0 nor rate x value
        self.assertFalse(self.run_rows(header, [r]).ok)

    def test_export_rules_urp_pin_state(self):
        header, H, rows, make_wop, make_export = self._sup_rows()
        a, b, c, d = rows[0], rows[1], rows[2], rows[3]
        a[H["Supply Type code"]] = "EXPWP"                    # export but a real GSTIN
        b[H["Supply Type code"]] = "B2B"; make_export(b)      # URP on a normal B2B invoice
        c[H["Supply Type code"]] = "EXPWP"; make_export(c); c[H["Buyer Pin Code"]] = "560001"
        d[H["Supply Type code"]] = "EXPWP"; make_export(d); d[H["Buyer State"]] = "DELHI"
        res = self.run_rows(header, [a, b, c, d])
        self.assertEqual(res.invoices_skipped, 4)
        msgs = " | ".join(m for _f, m in self._errors(res))
        for needle in ("must be URP", "only for exports", "999999", "OTHER COUNTRIES"):
            self.assertIn(needle, msgs)

    def test_reverse_charge_only_for_b2b_and_sez(self):
        header, H, rows, make_wop, make_export = self._sup_rows()
        ok_b2b, ok_sez, bad_dexp, bad_exp = rows[0], rows[1], rows[2], rows[3]
        for r in (ok_b2b, ok_sez, bad_dexp, bad_exp):
            r[H["Reverse Charge"]] = "Yes"
        ok_sez[H["Supply Type code"]] = "SEZWP"
        bad_dexp[H["Supply Type code"]] = "DEXP"
        bad_exp[H["Supply Type code"]] = "EXPWP"; make_export(bad_exp)
        res = self.run_rows(header, [ok_b2b, ok_sez, bad_dexp, bad_exp], skip_invalid=True)
        self.assertEqual((res.invoices_written, res.invoices_skipped), (2, 2))
        data = _load(res.output_files[0])
        self.assertEqual({x["TranDtls"]["RegRev"] for x in data}, {"Y"})

    def test_export_with_payment_total_may_exclude_tax(self):
        header, H, rows, make_wop, make_export = self._sup_rows()
        r = rows[0]; r[H["Supply Type code"]] = "EXPWP"; make_export(r)
        total = r[H["Taxable Value"]] + r[H["Other Charges"]]            # tax NOT included in the totals
        r[H["Item Total"]] = r[H["Total Invoice value"]] = total; r[H["Round off"]] = 0
        self.assertTrue(self.run_rows(header, [r]).ok)
        r[H["Supply Type code"]] = "SEZWP"; r[H["Buyer GSTIN"]] = rows[1][H["Buyer GSTIN"]]
        r[H["Buyer State"]] = rows[1][H["Buyer State"]]; r[H["Buyer Pin Code"]] = rows[1][H["Buyer Pin Code"]]
        self.assertFalse(self.run_rows(header, [r]).ok)                  # SEZWP must include the tax

    # ---- reverse charge Yes/No in any capitalisation, and RCMDOM / RCMIMP self-invoices ------------
    def test_reverse_charge_accepts_yes_no_in_any_case(self):
        header, rows = load_rows()
        k = header.index("Reverse Charge")
        values = ["YES", "NO", "yes", "no", "Yes", "No", "Y", "N"]
        for i, v in enumerate(values):
            rows[i][k] = v
        res = self.run_rows(header, rows[:8])
        self.assertTrue(res.ok, [i.message for i in res.issues if i.severity == ERROR])
        data = {x["DocDtls"]["No"]: x["TranDtls"]["RegRev"] for x in _load(res.output_files[0])}
        self.assertEqual([data[rows[i][3]] for i in range(8)], ["Y", "N", "Y", "N", "Y", "N", "Y", "N"])

    # ---- seller columns (v1.8) and RCMDOM / RCMIMP self-invoices ---------------------------------
    SELLER_COLS = ["Seller GSTIN", "Seller Legal Name", "Trade Name", "Seller Addr1", "Seller Addr2",
                   "Seller Location", "Seller Pin Code", "Seller State", "Phone No", "Email Id"]
    TRAVELOGY = ["18AAKCT8462E1ZY", "TRAVELOGY ONLINE PRIVATE LIMITED", "TRAVELOGY ONLINE PRIVATE LIMITED",
                 "A4, KRINE VISTA ANAND NAGAR BYE LANE-3 G S ROAD", "DISPUR, KAMRUP METROPOLITAN", "GUWAHATI",
                 "781005", "18", None, "Accounts@travelogy.in"]

    def _seller_sheet(self):
        header, rows = load_rows()
        header = header + self.SELLER_COLS
        for r in rows:
            r.extend(self.TRAVELOGY)
        return header, {h: i for i, h in enumerate(header)}, rows

    def _set_seller(self, r, H, values):
        for name, v in zip(self.SELLER_COLS, values):
            r[H[name]] = v

    def test_seller_columns_replace_the_fixed_seller_details(self):
        header, H, rows = self._seller_sheet()
        res = self.run_rows(header, rows[:3])
        self.assertTrue(res.ok, self._errors(res))
        x = _load(res.output_files[0])[0]
        s = x["SellerDtls"]
        self.assertEqual((s["Gstin"], s["Stcd"], s["Pin"], s["Ph"], s["Em"], s["TrdNm"]),
                         ("18AAKCT8462E1ZY", "18", 781005, None, "Accounts@travelogy.in",
                          "TRAVELOGY ONLINE PRIVATE LIMITED"))                  # e-mail exactly as typed
        # another seller: Delhi, GSTIN 07..., a phone number, no trade name / address 2 -> nulls
        other = ["07BEJPK3113E1ZX", "OTHER SELLER PVT LTD", None, "12 TEST ROAD", None, "NEW DELHI", 110001, 7,
                 "9876543210", "billing@other.in"]
        r = rows[0]; self._set_seller(r, H, other)
        r[H["Buyer GSTIN"]] = "07AAAPL1234C1ZV"; r[H["Buyer State"]] = "DELHI"; r[H["Buyer POS"]] = "DELHI"
        for name in ("Igst Amt (Rs)", "Igst Amt"):
            r[H[name]] = 0
        for name in ("Sgst Amt(Rs)", "Cgst Amt (Rs)", "Sgst Amt", "Cgst Amt"):
            r[H[name]] = r[H["Taxable Value"]] * 0.09
        res2 = self.run_rows(header, [r])
        errs = self._errors(res2)
        self.assertFalse([e for e in errs if "Seller" in e[0] or "Phone" in e[0] or "Email" in e[0]], errs)

    def test_seller_blank_optional_cells_become_null_and_state_may_be_code_or_name(self):
        header, H, rows = self._seller_sheet()
        for state in (18, "18", "ASSAM"):
            r = list(rows[0]); r[H["Seller State"]] = state
            for name in ("Trade Name", "Seller Addr2", "Phone No", "Email Id"):
                r[H[name]] = None
            res = self.run_rows(header, [r])
            self.assertTrue(res.ok, (state, self._errors(res)))
            s = _load(res.output_files[0])[0]["SellerDtls"]
            self.assertEqual((s["Stcd"], s["TrdNm"], s["Addr2"], s["Ph"], s["Em"]), ("18", None, None, None, None))

    def test_blank_seller_block_falls_back_to_travelogy_but_not_for_rcm(self):
        header, H, rows = self._seller_sheet()
        r = list(rows[0]); self._set_seller(r, H, [None] * 10)
        res = self.run_rows(header, [r])
        self.assertTrue(res.ok, self._errors(res))
        s = _load(res.output_files[0])[0]["SellerDtls"]
        self.assertEqual((s["Gstin"], s["Em"]), ("18AAKCT8462E1ZY", "accounts@travelogy.in"))
        r[H["Supply Type code"]] = "RCMDOM"
        self.assertFalse(self.run_rows(header, [r]).ok)

    def test_seller_errors(self):
        header, H, rows = self._seller_sheet()
        def case(**changes):
            r = list(rows[0])
            for k, v in changes.items():
                r[H[k.replace("_", " ")]] = v
            res = self.run_rows(header, [r])
            return " | ".join(f"{f}: {m}" for f, m in self._errors(res))
        self.assertIn("Seller GSTIN: is empty", case(**{"Seller GSTIN": None}))
        self.assertIn("not a valid 15-character", case(**{"Seller GSTIN": "18AAKCT8462E1Z"}))
        self.assertIn("does not match the Seller GSTIN", case(**{"Seller State": "07"}))
        self.assertIn("Seller Pin Code", case(**{"Seller Pin Code": "7810"}))
        self.assertIn("Seller State", case(**{"Seller State": "ATLANTIS"}))
        self.assertIn("Phone No", case(**{"Phone No": "12ab"}))
        self.assertIn("Email Id", case(**{"Email Id": "not-an-email"}))
        self.assertIn("URP is only for RCMDOM", case(**{"Seller GSTIN": "URP"}))

    def test_cgst_sgst_or_igst_follow_the_sellers_state(self):
        header, H, rows = self._seller_sheet()
        r = list(rows[1])                                    # a normal inter-state row: IGST, seller Assam
        self.assertTrue(self.run_rows(header, [r]).ok)
        # same row, but the seller is now in the buyer's state -> must be CGST + SGST, so the IGST is an error
        gst = r[H["Buyer GSTIN"]]
        self._set_seller(r, H, [gst, "LOCAL SELLER", None, "ROAD 1", None, "CITY", 700001, gst[:2], None, None])
        res = self.run_rows(header, [r])
        self.assertTrue(any("same" in m for _f, m in self._errors(res)))

    def _rcm(self, supplier, sup="RCMDOM", date="16/12/2026", intra=True, ass=200):
        """A reverse-charge self-invoice row: Seller columns = the unregistered supplier, Buyer = Travelogy."""
        header, H, rows = self._seller_sheet()
        r = rows[0]
        self._set_seller(r, H, supplier)
        for name, v in (("Supply Type code", sup), ("Reverse Charge", "Yes"), ("Document Date (DD/MM/YYYY)", date),
                        ("Buyer GSTIN", "18AAKCT8462E1ZY"), ("Buyer Legal Name", "Travelogy Online Private Limited"),
                        ("Buyer POS", "ASSAM"), ("Buyer Addr1", "GS ROAD"), ("Buyer Addr2", "GUWAHATI"),
                        ("Buyer Location", "GUWAHATI"), ("Buyer Pin Code", 781005), ("Buyer State", "ASSAM"),
                        ("Quantity", 1), ("Unit Price", ass), ("Gross Amount", ass), ("Taxable Value", ass),
                        ("GST Rate (%)", 18), ("Other Charges", 0), ("Round off", 0), ("Total Taxable Value", ass)):
            r[H[name]] = v
        tax = ass * 18 / 100
        half = tax / 2 if intra else 0
        for name in ("Sgst Amt(Rs)", "Cgst Amt (Rs)", "Sgst Amt", "Cgst Amt"):
            r[H[name]] = half
        for name in ("Igst Amt (Rs)", "Igst Amt"):
            r[H[name]] = 0 if intra else tax
        r[H["Item Total"]] = r[H["Total Invoice value"]] = ass + tax
        return header, H, r

    def test_rcmdom_supplier_in_the_same_state_gets_cgst_sgst(self):
        header, H, r = self._rcm(["URP", "ABCD", None, "GUWAHATI ASSAM", "GS ROAD", "GUWAHATI", 781005, 18, None, None])
        res = self.run_rows(header, [r])
        self.assertTrue(res.ok, self._errors(res))
        x = _load(res.output_files[0])[0]
        self.assertEqual((x["TranDtls"]["SupTyp"], x["TranDtls"]["RegRev"], x["DocDtls"]["Typ"]), ("RCMDOM", "Y", "INV"))
        s, b = x["SellerDtls"], x["BuyerDtls"]
        self.assertEqual((s["Gstin"], s["LglNm"], s["TrdNm"], s["Stcd"], s["Pin"], s["Ph"], s["Em"]),
                         ("URP", "ABCD", None, "18", 781005, None, None))
        self.assertEqual((b["Gstin"], b["LglNm"], b["Pos"], b["Stcd"]), ("18AAKCT8462E1ZY",
                                                                          "Travelogy Online Private Limited", "18", "18"))
        self.assertEqual((x["ItemList"][0]["CgstAmt"], x["ItemList"][0]["SgstAmt"], x["ItemList"][0]["IgstAmt"]), (18, 18, 0))

    def test_rcmdom_supplier_in_another_state_needs_igst(self):
        supplier = ["URP", "ABCD", None, "ROAD 1", "MN ROAD", "DELHI", "110001", "07", None, None]
        header, H, r = self._rcm(supplier, intra=False)
        res = self.run_rows(header, [r])
        self.assertTrue(res.ok, self._errors(res))
        self.assertEqual(_load(res.output_files[0])[0]["ItemList"][0]["IgstAmt"], 36)
        header, H, bad = self._rcm(supplier, intra=True)         # CGST+SGST for a Delhi supplier
        res = self.run_rows(header, [bad])
        self.assertTrue(any("same" in m or "IGST" in m for _f, m in self._errors(res)), self._errors(res))

    def test_rcmimp_import_of_services(self):
        supplier = ["URP", "XYZ", None, "LONDON", "UK ROAD", "LONDON", 999999, 96, None, None]
        header, H, r = self._rcm(supplier, sup="RCMIMP", intra=False)
        res = self.run_rows(header, [r])
        self.assertTrue(res.ok, self._errors(res))
        self.assertEqual((res.errors, res.warnings), (0, 0))              # nothing about an origin country
        x = _load(res.output_files[0])[0]
        self.assertEqual((x["SellerDtls"]["Gstin"], x["SellerDtls"]["Stcd"], x["SellerDtls"]["Pin"],
                          x["BuyerDtls"]["Pos"]), ("URP", "96", 999999, "18"))
        self.assertEqual(x["ItemList"][0]["IgstAmt"], 36)
        self.assertNotIn("OrgCntry", x["ItemList"][0])                     # origin country is not written

    def test_origin_country_column_is_ignored(self):
        supplier = ["URP", "XYZ", None, "LONDON", "UK ROAD", "LONDON", 999999, 96, None, None]
        header, H, r = self._rcm(supplier, sup="RCMIMP", intra=False)
        res = self.run_rows(header + ["Origin Country"], [r + ["GB"]])
        self.assertTrue(res.ok, self._errors(res))
        self.assertNotIn("OrgCntry", json.dumps(_load(res.output_files[0])))

    def test_rcm_rule_violations_are_reported(self):
        ok_dom = ["URP", "ABCD", None, "GUWAHATI", None, "GUWAHATI", 781005, 18, None, None]
        ok_imp = ["URP", "XYZ", None, "LONDON", None, "LONDON", 999999, 96, None, None]
        def msgs(supplier, sup="RCMDOM", intra=True, mutate=None, **kw):
            header, H, r = self._rcm(supplier, sup=sup, intra=intra, **kw)
            if mutate:
                mutate(r, H)
            res = self.run_rows(header, [r])
            self.assertFalse(res.ok)
            return " | ".join(f"{f}: {m}" for f, m in self._errors(res))
        self.assertIn("must be URP", msgs(["29AABCU9603R1ZX", "ABCD", None, "X", None, "BLR", 560001, 29, None, None]))
        self.assertIn("Reverse Charge must be Yes", msgs(ok_dom, mutate=lambda r, H: r.__setitem__(H["Reverse Charge"], "No")))
        self.assertIn("15/12/2026", msgs(ok_dom, date="14/12/2026"))
        self.assertIn("only for RCMIMP", msgs(["URP", "ABCD", None, "X", None, "Y", 999999, 96, None, None]))
        self.assertIn("state code must be 96", msgs(["URP", "XYZ", None, "LONDON", None, "LONDON", 999999, 18, None, None],
                                                    sup="RCMIMP", intra=False))
        self.assertIn("999999", msgs(["URP", "XYZ", None, "LONDON", None, "LONDON", 560001, 96, None, None],
                                     sup="RCMIMP", intra=False))
        def goods(r, H):
            r[H["HSN code"]] = "8471"; r[H["Is_Service"]] = "No"
        self.assertIn("SERVICES", msgs(ok_imp, sup="RCMIMP", intra=False, mutate=goods))

    def test_schema_limits_for_the_seller_block(self):
        header, H, rows = self._seller_sheet()
        def case(**changes):
            r = list(rows[0])
            for k, v in changes.items():
                r[H[k.replace("_", " ")]] = v
            res = self.run_rows(header, [r])
            return res, " | ".join(f"{f}: {m}" for f, m in self._errors(res))
        res, m = case(**{"Seller Location": "X" * 51})              # seller Loc is 3-50 in the portal schema
        self.assertIn("Seller Location", m)
        res, m = case(**{"Seller Location": "X" * 50})
        self.assertTrue(res.ok, m)
        res, m = case(**{"Seller Addr2": "ABC"})                   # exactly 3 characters is fine
        self.assertTrue(res.ok, m)
        self.assertIn("Seller Addr2", case(**{"Seller Addr2": "UK"})[1])
        self.assertIn("Email Id", case(**{"Email Id": "bad name@x.in"})[1])        # space not allowed
        res, m = case(**{"Email Id": "Accounts@Travelogy.IN"})
        self.assertTrue(res.ok, m)
        self.assertIn("Seller Pin Code", case(**{"Seller Pin Code": "012345"})[1])  # may not start with 0

    def test_buyer_state_and_pos_accept_codes_or_names(self):
        header, H, rows = self._seller_sheet()
        r = list(rows[1]); gst = r[H["Buyer GSTIN"]]
        for state, pos in ((gst[:2], gst[:2]), (int(gst[:2]), "ASSAM")):
            r2 = list(r)
            r2[H["Buyer State"]] = state; r2[H["Buyer POS"]] = pos
            res = self.run_rows(header, [r2])
            self.assertTrue(res.ok, (state, self._errors(res)))
            b = _load(res.output_files[0])[0]["BuyerDtls"]
            self.assertEqual((b["Stcd"], b["Pos"]), (gst[:2], gst[:2]))

    def test_users_new_layout_example_sheet(self):
        """The accounts team's example (RCMDOM, RCMIMP, B2B, SEZWOP rows with the new Seller columns)."""
        res = generate(os.path.join(FIX, "new_layout_example.xlsx"), self.tmp, base_name="n", skip_invalid=True)
        issues = [(i.excel_row, i.field, i.message) for i in res.issues if i.severity == ERROR]
        # rows 3 and 4 reuse Document Number IG26I004459 for the same seller (URP) and document type -> error;
        # rows 2 and 5 share DG26I023762 but have different sellers (URP vs Travelogy) -> allowed
        dup = [(r, m) for r, f, m in issues if f == "Document Number"]
        self.assertEqual(sorted(r for r, _m in dup), [3, 4])
        self.assertTrue(all("needs its own number" in m for _r, m in dup))
        # row 3 (RCMIMP) has a 2-character Seller Addr2 ("UK"); the portal wants at least 3
        self.assertTrue(any(r == 3 and f == "Seller Addr2" and "'UK' has 2" in m for r, f, m in issues))
        # row 4 (RCMDOM, Delhi supplier, place of supply Assam) must use IGST, the sheet has CGST+SGST
        self.assertTrue(any(r == 4 and "use IGST only" in m for r, f, m in issues))
        self.assertTrue(res.ok)
        invoices = _load(res.output_files[0])
        self.assertEqual(sorted(x["DocDtls"]["No"] for x in invoices),
                         ["DG26I023762", "DG26I023762", "DG26I023853", "DG26I023885", "IG26I004566",
                          "IG26I004714", "IG26I004727"])
        types = {(x["DocDtls"]["No"], x["TranDtls"]["SupTyp"]): x for x in invoices}
        rcm = types[("DG26I023762", "RCMDOM")]
        self.assertEqual((rcm["SellerDtls"]["Gstin"], rcm["SellerDtls"]["LglNm"], rcm["SellerDtls"]["TrdNm"]),
                         ("URP", "ABCD", None))
        b2b = types[("DG26I023853", "B2B")]
        self.assertEqual((b2b["SellerDtls"]["Em"], b2b["SellerDtls"]["Ph"], b2b["SellerDtls"]["Stcd"]),
                         ("Accounts@travelogy.in", None, "18"))
        self.assertEqual(types[("IG26I004566", "SEZWOP")]["ItemList"][0]["IgstAmt"], 0)

    def test_gstin_checksum(self):
        self.assertTrue(gstin_check_digit_ok("18AAKCT8462E1ZY"))
        self.assertTrue(gstin_check_digit_ok("27AAECR8945A1ZB"))
        self.assertFalse(gstin_check_digit_ok("27AAECR8945A1ZC"))

    # ---- error detection -------------------------------------------------------------
    def test_errors_block_output_by_default_and_can_be_skipped(self):
        header, rows = load_rows()
        rows[0][5] = "27AAECR8945A1Z"            # truncated GSTIN
        rows[1][3] = "0ABC123"                    # doc no starting with 0
        rows[2][12] = "GUJARAT"                   # state does not match GSTIN
        res = self.run_rows(header, rows)
        self.assertFalse(res.ok)
        self.assertEqual(res.output_files, [])
        self.assertEqual(res.invoices_skipped, 3)
        self.assertEqual(res.errors, 3)
        res2 = self.run_rows(header, rows, skip_invalid=True)
        self.assertTrue(res2.ok)
        self.assertEqual((res2.invoices_written, res2.invoices_skipped), (195, 3))

    def test_tax_and_total_mismatch_detected(self):
        header, rows = load_rows()
        rows[0][25] = 99.0                        # Igst wrong by a lot
        rows[1][27] = 1                           # Item Total wrong
        res = self.run_rows(header, rows)
        errs = {(i.doc_no, i.field) for i in res.issues if i.severity == ERROR}
        self.assertIn((rows[0][3], "Igst Amt (Rs)"), errs)
        self.assertIn((rows[1][3], "Item Total"), errs)

    def test_igst_on_intra_state_is_error(self):
        header, rows = load_rows()
        assam = next(r for r in rows if r[5].startswith("18"))
        assam[23] = assam[24] = 0
        assam[25] = 45
        assam[29] = assam[30] = 0
        assam[31] = 45
        res = self.run_rows(header, rows)
        self.assertTrue(any(i.severity == ERROR and "IGST" in i.message for i in res.issues))

    def test_unsupported_constants_are_reported(self):
        header, rows = load_rows()
        rows[0][2] = "Proforma Invoice"       # unknown document type
        rows[1][0] = "XYZ"                    # not a valid supply type
        rows[2][2] = None                     # document type blank
        res = self.run_rows(header, rows)
        self.assertEqual(res.invoices_skipped, 3)
        self.assertEqual(res.errors, 3)

    def test_nonzero_discount_is_not_silently_dropped(self):
        header, rows = load_rows()
        header = header + ["Discount"]
        for r in rows:
            r.append(None)
        rows[0][-1] = 50
        res = self.run_rows(header, rows)
        self.assertTrue(any("always 0" in i.message for i in res.issues))

    def test_missing_column_is_reported_clearly(self):
        header, rows = load_rows()
        k = header.index("HSN code")
        header = header[:k] + header[k + 1:]
        rows = [r[:k] + r[k + 1:] for r in rows]
        res = self.run_rows(header, rows)
        self.assertFalse(res.ok)
        self.assertIn("HSN code", res.fatal_error)

    def test_columns_found_by_name_not_position(self):
        header, rows = load_rows()
        order = list(range(len(header)))[::-1]
        res = self.run_rows([header[i] for i in order], [[r[i] for i in order] for r in rows])
        self.assertTrue(res.ok)
        self.assertEqual(res.invoices_written, 198)

    def test_real_excel_dates_and_numbers_stored_as_text(self):
        import datetime
        header, rows = load_rows()
        rows[0][4] = datetime.datetime(2026, 11, 13)
        rows[0][11] = 700014            # pin as number
        rows[0][20] = "200"             # amounts as text
        res = self.run_rows(header, rows)
        self.assertTrue(res.ok, [i.message for i in res.issues if i.severity == ERROR])
        data = _load(res.output_files[0])
        inv = next(i for i in data if i["DocDtls"]["No"] == rows[0][3])
        self.assertEqual((inv["DocDtls"]["Dt"], inv["BuyerDtls"]["Pin"]), ("13/11/2026", 700014))

    # ---- multi-line invoices -------------------------------------------------------------
    def test_multi_line_invoice_is_grouped(self):
        header, rows = load_rows()
        a = list(rows[0]); b = list(rows[0])
        b[13] = 2                                   # Sl.No. 2 on the same document
        # one invoice, two lines; totals repeated on both rows as in the template
        a[26] = 17000; a[27] = 17236
        b[26] = 1000;  b[27] = 1236
        for r in (a, b):
            r[28], r[31], r[33] = 200, 36, 0
        a[29] = a[30] = b[29] = b[30] = 0
        # totals: AssVal=400, Igst=72, other(items)=18000, total=18472
        for r in (a, b):
            r[28], r[31], r[33] = 400, 72, 18472
        res = self.run_rows(header, [a, b] + rows[1:5])
        self.assertTrue(res.ok, [(i.field, i.message) for i in res.issues if i.severity == ERROR])
        data = _load(res.output_files[0])
        inv = next(i for i in data if i["DocDtls"]["No"] == rows[0][3])
        self.assertEqual([x["SlNo"] for x in inv["ItemList"]], ["1", "2"])
        self.assertEqual(inv["ValDtls"]["AssVal"], 400)

    # ---- size limit / split ---------------------------------------------------------------
    def test_large_file_is_split_under_limit(self):
        header, rows = load_rows()
        big = []
        for n in range(1500):
            r = list(rows[n % len(rows)])
            r[3] = f"TEST{n:06d}"
            big.append(r)
        res = self.run_rows(header, big, max_mb=2.0)
        self.assertTrue(res.ok)
        self.assertGreaterEqual(len(res.output_files), 2)
        total = 0
        for f in res.output_files:
            self.assertLess(os.path.getsize(f), 2 * 1024 * 1024)
            total += len(_load(f))
        self.assertEqual(total, 1500)

    def test_speed_on_10000_rows(self):
        header, rows = load_rows()
        big = []
        for n in range(10000):
            r = list(rows[n % len(rows)])
            r[3] = f"SPD{n:07d}"
            big.append(r)
        t = time.perf_counter()
        res = self.run_rows(header, big, max_mb=None)
        dt = time.perf_counter() - t
        self.assertTrue(res.ok)
        self.assertLess(dt, 15, f"10,000 invoices took {dt:.1f}s")
        print(f"\n   10,000 invoices -> {dt:.2f}s")

    def test_cancel(self):
        ev = threading.Event(); ev.set()
        res = generate(ACCOUNTS, self.tmp, cancel=ev)
        self.assertTrue(res.cancelled)
        self.assertEqual(os.listdir(self.tmp), [])

    def test_progress_is_monotonic(self):
        seen = []
        generate(ACCOUNTS, self.tmp, progress=lambda f, m: seen.append(f))
        self.assertEqual(seen, sorted(seen))
        self.assertEqual(seen[-1], 1.0)


if __name__ == "__main__":
    unittest.main(verbosity=2)
