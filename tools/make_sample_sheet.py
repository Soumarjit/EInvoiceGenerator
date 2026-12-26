"""Builds assets/sample_einvoice_data.xlsx - the example sheet shown in the program.

    python tools/make_sample_sheet.py  <earlier sample or full accounts sheet.xlsx>  [B2B rows to keep, default 12]

Takes the first 34 columns / first N rows of the source sheet, adds the Seller columns (Travelogy's details),
three clean RCM example rows, plus a "How to fill" sheet generated from
einvoice/guide.py.  The reader ignores the "How to fill" sheet.
"""
import copy
import os
import sys

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from einvoice.guide import COLUMN_GUIDE, NOTES   # noqa: E402

src = sys.argv[1]
keep = int(sys.argv[2]) if len(sys.argv) > 2 else 12
out = os.path.join(os.path.dirname(__file__), "..", "assets", "sample_einvoice_data.xlsx")

wb = load_workbook(src)
if "How to fill" in wb.sheetnames:
    del wb["How to fill"]
ws = wb.worksheets[0]
headings = [c.value for c in ws[1]]
BASE = headings.index("Total Invoice value") + 1                 # last of the 34 original columns
ws.delete_cols(BASE + 1, ws.max_column - BASE)                    # drop any Seller columns from an earlier sample
if ws.max_row > keep + 1:
    ws.delete_rows(keep + 2, ws.max_row - keep - 1)

NEW = ["Seller GSTIN", "Seller Legal Name", "Trade Name", "Seller Addr1", "Seller Addr2", "Seller Location",
       "Seller Pin Code", "Seller State", "Phone No", "Email Id"]
TRAVELOGY = ["18AAKCT8462E1ZY", "TRAVELOGY ONLINE PRIVATE LIMITED", "TRAVELOGY ONLINE PRIVATE LIMITED",
             "A4, KRINE VISTA ANAND NAGAR BYE LANE-3 G S ROAD", "DISPUR, KAMRUP METROPOLITAN", "GUWAHATI", 781005, 18,
             None, "accounts@travelogy.in"]
tmpl = ws.cell(1, BASE)
for i, name in enumerate(NEW, start=1):
    c = ws.cell(1, BASE + i, name)
    c.font, c.fill, c.border, c.alignment = (copy.copy(tmpl.font), copy.copy(tmpl.fill), copy.copy(tmpl.border),
                                             copy.copy(tmpl.alignment))
    ws.column_dimensions[get_column_letter(BASE + i)].width = 22 if i in (2, 3, 4) else 16
for r in range(2, ws.max_row + 1):
    for i, v in enumerate(TRAVELOGY, start=1):
        ws.cell(r, BASE + i, v)

# ---- three clean reverse-charge example rows (Seller = unregistered supplier, Buyer = Travelogy) -----------
H = {c.value: c.column for c in ws[1]}
def add_row(values):
    r = ws.max_row + 1
    for name, v in values.items():
        ws.cell(r, H[name], v)
    for col in range(1, ws.max_column + 1):                       # copy number formats from the row above
        ws.cell(r, col).number_format = ws.cell(r - 1, col).number_format
common = {"Reverse Charge": "Yes", "Document Type": "Tax Invoice", "Document Date (DD/MM/YYYY)": "16/12/2026",
          "Buyer GSTIN": "18AAKCT8462E1ZY", "Buyer Legal Name": "TRAVELOGY ONLINE PRIVATE LIMITED",
          "Buyer POS": "ASSAM", "Buyer Addr1": "A4, KRINE VISTA ANAND NAGAR BYE LANE-3 G S ROAD",
          "Buyer Addr2": "DISPUR, KAMRUP METROPOLITAN", "Buyer Location": "GUWAHATI", "Buyer Pin Code": 781005,
          "Buyer State": "ASSAM", "Sl.No.": 1, "Is_Service": "Yes", "Quantity": 1, "Unit": "OTHERS",
          "Unit Price": 100000, "Gross Amount": 100000, "Taxable Value": 100000, "GST Rate (%)": 18,
          "Other Charges": 0, "Total Taxable Value": 100000, "Round off": 0, "Item Total": 118000,
          "Total Invoice value": 118000}
add_row({**common, "Supply Type code": "RCMDOM", "Document Number": "RCMDOM0001",
         "Product Description": "OFFICE RENT - RCMDOM, SUPPLIER IN ASSAM (CGST + SGST)", "HSN code": "997212",
         "Sgst Amt(Rs)": 9000, "Cgst Amt (Rs)": 9000, "Igst Amt (Rs)": 0, "Sgst Amt": 9000, "Cgst Amt": 9000,
         "Igst Amt": 0, "Seller GSTIN": "URP", "Seller Legal Name": "SAMPLE LANDLORD",
         "Seller Addr1": "HOUSE 1, SAMPLE ROAD", "Seller Location": "GUWAHATI", "Seller Pin Code": 781001,
         "Seller State": 18})
add_row({**common, "Supply Type code": "RCMDOM", "Document Number": "RCMDOM0002",
         "Product Description": "CONSULTANCY - RCMDOM, SUPPLIER IN DELHI (IGST)", "HSN code": "998311",
         "Sgst Amt(Rs)": 0, "Cgst Amt (Rs)": 0, "Igst Amt (Rs)": 18000, "Sgst Amt": 0, "Cgst Amt": 0,
         "Igst Amt": 18000, "Seller GSTIN": "URP", "Seller Legal Name": "SAMPLE CONSULTANT",
         "Seller Addr1": "12 SAMPLE STREET", "Seller Location": "NEW DELHI", "Seller Pin Code": 110001,
         "Seller State": "07"})
add_row({**common, "Supply Type code": "RCMIMP", "Document Number": "RCMIMP0001",
         "Product Description": "SOFTWARE SERVICE FROM ABROAD - RCMIMP (IGST)", "HSN code": "998439",
         "Sgst Amt(Rs)": 0, "Cgst Amt (Rs)": 0, "Igst Amt (Rs)": 18000, "Sgst Amt": 0, "Cgst Amt": 0,
         "Igst Amt": 18000, "Seller GSTIN": "URP", "Seller Legal Name": "SAMPLE FOREIGN SUPPLIER LTD",
         "Seller Addr1": "1 SAMPLE STREET", "Seller Addr2": "LONDON, UK", "Seller Location": "LONDON",
         "Seller Pin Code": 999999, "Seller State": 96})
ws.freeze_panes = "A2"

# ---- "How to fill" sheet ---------------------------------------------------------------------------
g = wb.create_sheet("How to fill")
g.append(["Column heading (row 1 of your sheet)", "Needed", "What to enter", "Example"])
for c in g[1]:
    c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="0F766E")
for row in COLUMN_GUIDE:
    g.append(list(row))
g.append([])
for title, bullets in NOTES:
    g.append([title]); g.cell(g.max_row, 1).font = Font(bold=True, color="0F766E")
    for b in bullets:
        g.append(["•  " + b]); g.merge_cells(start_row=g.max_row, start_column=1, end_row=g.max_row, end_column=4)
        g.cell(g.max_row, 1).alignment = Alignment(wrap_text=True, vertical="top")
        g.row_dimensions[g.max_row].height = 32 if len(b) > 110 else 18
    g.append([])
for col, w in zip("ABCD", (34, 11, 92, 28)):
    g.column_dimensions[col].width = w
for r in range(2, len(COLUMN_GUIDE) + 2):
    for c in g[r]:
        c.alignment = Alignment(wrap_text=True, vertical="top")
g.freeze_panes = "A2"

os.makedirs(os.path.dirname(out), exist_ok=True)
wb.save(out)
print("saved", os.path.abspath(out), "| columns:", ws.max_column, "| data rows:", ws.max_row - 1)
