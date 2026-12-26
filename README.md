# Travelogy E-Invoice JSON Generator

Excel sheet in  ->  GST e-Invoice JSON out (same layout as E-INVOICE_V1_JSON.json).
Handles Supply Type Code B2B, SEZWP, SEZWOP, EXPWP, EXPWOP and DEXP (exports: buyer GSTIN URP, state
OTHER COUNTRIES, PIN 999999 -> Pos/Stcd 96; SEZ and exports always IGST; ...WOP may have IGST 0).
Handles Tax Invoices (INV) and Credit Notes (CRN) - read from the Document Type column - plus
Reverse Charge Yes/No and Is_Service Yes/No. Invoices and credit notes in one sheet are written
to separate files named E-INVOICE_V1_JSON_<INV|CRN>_<first date>_TO_<last date>.json

## For the accounts team
1. Open the program (EInvoiceGenerator.exe).
2. Browse -> pick the Excel sheet (.xlsx / .xlsm).
3. Generate JSON.  198 invoices take well under a second; 10,000 take a few seconds.
The JSON is saved next to the Excel file (or in the folder you choose) as
E-INVOICE_<date>_<time>.json.  If any invoice has an error, nothing is written and the
screen lists the exact Excel row and column to fix.

## For IT (Redox)
    pip install -r requirements.txt
    python run_app.py                      # window
    python cli.py sheet.xlsx -o out_dir    # command line
    python -m unittest discover -s tests   # 67 tests incl. byte-for-byte checks vs both reference JSONs (invoice + credit note)
    build_exe.bat                          # Windows: creates dist\EInvoiceGenerator.exe

Layout: einvoice/constants.py (all fixed values) · masters.py (state/unit codes) ·
reader.py (Excel, columns found by header name) · builder.py (rows -> invoices) ·
validator.py (GST rules) · writer.py (exact JSON layout, auto-split) · engine.py · gui.py

## App icon
assets/app_icon.ico (multi-size, built from Validated_JSON_Invoice_Icon.png) is used for the .exe file icon
(PyInstaller --icon in build_exe.bat) and for the window/taskbar icon.

## Portal sign-in (v1.3)
Green header: User name + Password (+ eye, Save, Login to IRN Portal, Forget saved login) and a small "Open IRN Portal" button.
* Password box: each typed letter shows briefly, then becomes a dot; hold the eye button to see it all.
* "Login to IRN Portal": starts the default browser (Chrome/Edge/Brave/...; Edge/Chrome/Brave if the default is
  Firefox etc.) in a clean temporary profile, clicks "Login" and fills the user name + password. The CAPTCHA is
  typed by the user; the final Login is pressed by the user.
* "Save": stores the login encrypted with Windows DPAPI in %APPDATA%\TravelogyEInvoice\credentials.bin,
  bound to this Windows user AND this PC (MachineGuid). A copied file/exe/zip shows blank fields elsewhere.
  Check on Windows with:  python -m einvoice.secure_store
* If auto-fill cannot find a page element it writes %APPDATA%\TravelogyEInvoice\login_debug.txt
  (element names only, never the password) - send that file to fix the selectors.
* Tests: pip install websocket-client; for the real-browser test set CHROMIUM_PATH to a chrome/chromium exe.

## Sample sheet & notes (v1.5)
Button "View sample sheet & notes" in step 1 (plus a yellow note under it) opens a window with:
* the sample Excel (assets/sample_einvoice_data.xlsx: first 12 rows of the accounts sheet + a "How to fill" sheet),
  with "Save a copy" and "Open in Excel" buttons;
* a column-by-column guide and the important notes (text lives in einvoice/guide.py).
Rebuild the sample from a full sheet:  python tools/make_sample_sheet.py "EINVOICE DATA.xlsx" 12

## v1.6
* Everything below the green bar scrolls (side scroll bar) so all totals are reachable on small screens;
  the window scrolls to the results after each run.
* Yellow note removed; the highlighted button "Before proceeding: View Sample sheet & Important notes" opens the
  guide window, which now starts with a step-by-step "How to use" tab.
* "@SG" signature in the bottom-right corner (einvoice/gui.py, footer in _build_body).

## v1.7
* Supply Type Code now also accepts RCMDOM and RCMIMP (recipient-generated reverse-charge self-invoices).
  For these the sheet's "Buyer ..." block is read as the unregistered SUPPLIER (GSTIN URP): JSON seller = supplier,
  JSON buyer = Travelogy; Pos from "Buyer POS" (blank = 18); RegRev must be Y; documents dated >= 15/12/2026;
  RCMDOM -> CGST+SGST if supplier state == place of supply else IGST; RCMIMP -> IGST only, service HSN,
  State 96, PIN 999999 and an "Origin Country" column (2-letter code) written as item "OrgCntry".
* Reverse Charge accepts YES / NO in any capitals (JSON: Y / N).
* Open point: "Version" in the JSON is still "1.1" (see einvoice/writer.py / constants.SCHEMA_VERSION) - confirm on the
  portal whether the new supply types need another value.

## v1.7 - revision with Seller columns (label kept at v1.7 at the owner's request)
* Seller columns in the sheet (Seller GSTIN, Seller Legal Name, Trade Name, Seller Addr1, Seller Addr2, Seller Location,
  Seller Pin Code, Seller State, Phone No, Email Id) now fill the JSON "SellerDtls" exactly as typed; blank optional
  cells (Trade Name, Addr2, Phone, Email) -> null. Seller State = 2-digit code or state name. No Seller columns (or an
  all-blank block on a normal row) -> Travelogy's fixed details as before.
* RCMDOM / RCMIMP corrected: Seller columns = unregistered supplier (GSTIN URP), Buyer columns = Travelogy
  (the first v1.7 draft wrongly assumed the supplier sat in the Buyer columns). CGST+SGST vs IGST = Seller State vs place of supply.
* A Document Number used for two different invoices (different supply type / seller / buyer) is one clear error.
* Missing Origin Country on RCMIMP is a warning (not verified against an official sample).
* A Document Number is a duplicate only when document type, SELLER GSTIN and number all match (the portal's IRN
  is built from them); the same number for a B2B invoice (seller Travelogy) and an RCM invoice (seller URP) is allowed.
* Error messages now show the value and the states involved (e.g. "'UK' has 2 character(s) - the portal needs 3 to 100").
* Origin Country removed completely: RCMIMP rows are written without "OrgCntry" and no warning is shown; an
  "Origin Country" column in a sheet is simply ignored.
* Seller limits now follow the portal schema in the template: Addr2 3-100, Location 3-50, e-mail pattern
  [a-zA-Z0-9+_.-]+@[a-zA-Z0-9.-]+ (6-100 chars), PIN 100000-999999, phone 6-12 digits.
* Buyer State / Buyer POS accept a 2-digit state code as well as a state name.
