"""Text shown in the "Sample sheet & notes" window and written into the sample workbook.

Keeping it in one place means the screen, the sample Excel and the rules stay in step.
"""

SHORT_NOTE = (
    "📝 Note:  Supply Type Code accepts B2B, SEZWP, SEZWOP, EXPWP, EXPWOP, DEXP, RCMDOM and RCMIMP - check the values "
    "before proceeding.   Document Type: Tax Invoice or Credit Note.   Reverse Charge and Is_Service: Yes or No.")

# (title, text) - the step-by-step "How to use" tab, written for someone who has never seen the program
HOW_TO_USE = [
    ("Prepare your Excel sheet",
     "Use the same headings as on the 'Sample sheet' tab (headings in row 1, one row per invoice line). Check the "
     "values of Supply Type Code, Document Type, Reverse Charge and Is_Service - see 'Important notes'."),
    ("Step 1 - Choose the Excel sheet",
     "Press Browse and pick your .xlsx or .xlsm file. Save it first - do not leave unsaved changes in Excel."),
    ("Step 2 - Where to save and the options",
     "By default the JSON is saved next to the Excel file; press Change to pick another folder.  "
     "'Sort invoices by Document Number' (recommended, matches the reference files).  "
     "'Skip invoices that have errors' writes only the valid invoices - normally leave it unticked so nothing is missed.  "
     "'Split files bigger than 2 MB' keeps each file small enough for the portal.  "
     "'Write Tax Invoices and Credit Notes in separate files' makes one JSON per document type."),
    ("Step 3 - Generate JSON",
     "Press Generate JSON. A progress bar runs and, if everything is fine, a green message and the totals appear: "
     "documents, line items, taxable value, other charges, round off, SGST, CGST, IGST and invoice value. Compare "
     "them with your Excel. If the sheet has both Tax Invoices and Credit Notes, use the switch above the totals to "
     "see each. 'Show JSON in folder' opens the folder with the file(s). Scroll down if the results do not fit the "
     "window."),
    ("If something is wrong",
     "A red message says 'Nothing was written' and a table lists the Excel row, document number, column and what to "
     "fix - click a row to read it in full. Fix the Excel sheet and press Generate JSON again. 'Save issue list (CSV)' "
     "keeps the list. Yellow warnings are only advice - the file is still written."),
    ("Upload to the IRN portal",
     "Upload the JSON file(s) in the portal's bulk IRN generation (JSON upload) option. Tax Invoices and Credit Notes "
     "are separate files - upload each one."),
    ("Portal sign-in (optional, green bar at the top)",
     "Type your portal User name and Password (hold the eye button to check what you typed) and press 'Login to IRN "
     "Portal': the browser opens the portal, clicks Login and fills your details - you only type the CAPTCHA and press "
     "Login. 'Save' keeps the login encrypted on this PC only (other PCs see blank boxes); 'Forget saved login' removes "
     "it. 'Open IRN Portal' just opens the website."),
]

SAMPLE_INTRO = (
    "This is how your Excel sheet should look: the same headings in row 1, one row per invoice line. "
    "The column order does not matter, extra columns are ignored, but the heading names must match.")

# (heading, needed, what to enter, example)
COLUMN_GUIDE = [
    ("Supply Type code", "Required", "B2B, SEZWP, SEZWOP, EXPWP, EXPWOP, DEXP, RCMDOM or RCMIMP", "B2B"),
    ("Reverse Charge", "Optional", "YES or NO (any capitals). Blank = No, but Yes for RCMDOM / RCMIMP. "
                                   "Yes is allowed only for B2B, SEZ and RCM", "No"),
    ("Document Type", "Required", "Tax Invoice or Credit Note", "Tax Invoice"),
    ("Document Number", "Required",
     "Up to 16 characters: letters, digits, / and -. Must not start with 0, / or -", "DG26H023777"),
    ("Document Date (DD/MM/YYYY)", "Required", "Day/Month/Year. Not before 01/10/2020", "13/11/2026"),
    ("Buyer GSTIN", "Required", "15-character GSTIN. Type URP for exports (EXPWP / EXPWOP). For RCMDOM / RCMIMP the "
                                "buyer is Travelogy: 18AAKCT8462E1ZY", "19APGPB2397N1ZF"),
    ("Buyer Legal Name", "Required", "3 to 100 characters, no double quotes or back-slashes", "ANITA TOURS AND TRAVELS"),
    ("Buyer POS", "Required", "State name or 2-digit state code. The JSON takes Pos from the first 2 digits of the "
                              "Buyer GSTIN (96 for exports); for RCMDOM / RCMIMP it is the place of supply",
     "WEST BENGAL"),
    ("Buyer Addr1", "Required", "Up to 100 characters", "1ST FLOOR, ROOM NO. 23, 3A"),
    ("Buyer Addr2", "Optional", "May be blank. If filled: 3 to 100 characters", "CHOWRINGHEE PLACE"),
    ("Buyer Location", "Required", "City / town, 3 to 100 characters", "KOLKATA"),
    ("Buyer Pin Code", "Required", "6 digits. Exports: 999999", "700014"),
    ("Buyer State", "Required", "State name or 2-digit code. It must match the first 2 digits of the GSTIN. "
                                "Exports: OTHER COUNTRIES (96)", "WEST BENGAL"),
    ("Sl.No.", "Required", "Line number inside the invoice: 1, 2, 3 ...", "1"),
    ("Product Description", "Required", "Up to 300 characters", "AIR TICKET SERVICE CHARGE"),
    ("Is_Service", "Required", "Yes or No. Services use an HSN starting with 99; goods use another HSN", "Yes"),
    ("HSN code", "Required", "4 to 8 digits", "998551"),
    ("Quantity", "Required", "Number", "2"),
    ("Unit", "Required", "Unit name from the portal list, e.g. OTHERS, NUMBERS, PIECES", "OTHERS"),
    ("Unit Price", "Required", "Price of ONE unit. Quantity × Unit Price must equal Gross Amount", "100"),
    ("Gross Amount", "Required", "Quantity × Unit Price", "200"),
    ("Taxable Value", "Required", "Same as Gross Amount (no discount)", "200"),
    ("GST Rate (%)", "Required", "The single total rate, e.g. 18 (do not split it)", "18"),
    ("Sgst Amt(Rs)", "Required", "Half the GST - only when the seller's state and the place of supply are the same "
                                 "(e.g. Assam seller, buyer GSTIN starts 18). Otherwise 0", "0"),
    ("Cgst Amt (Rs)", "Required", "Half the GST - only when the seller's state and the place of supply are the same. "
                                  "Otherwise 0", "0"),
    ("Igst Amt (Rs)", "Required", "Taxable Value × rate when the states differ; always for SEZ, exports and RCMIMP "
                                  "(0 is accepted for SEZWOP / EXPWOP)", "36"),
    ("Other Charges", "Optional", "Non-GST amount added to the line (blank = 0)", "17000"),
    ("Item Total", "Required", "Taxable Value + GST + Other Charges (+ Round off on a one-line invoice)", "17236"),
    ("Total Taxable Value", "Required", "Invoice total of Taxable Value", "200"),
    ("Sgst Amt", "Required", "Invoice total of Sgst", "0"),
    ("Cgst Amt", "Required", "Invoice total of Cgst", "0"),
    ("Igst Amt", "Required", "Invoice total of Igst", "36"),
    ("Round off", "Required", "Rounding to the whole rupee, can be negative (e.g. -0.04)", "0"),
    ("Total Invoice value", "Required", "Final invoice amount", "17236"),
    ("Seller GSTIN", "Required", "GSTIN of the seller, e.g. Travelogy 18AAKCT8462E1ZY. For RCMDOM / RCMIMP type URP "
                                 "(the unregistered supplier is the seller)", "18AAKCT8462E1ZY"),
    ("Seller Legal Name", "Required", "3 to 100 characters", "TRAVELOGY ONLINE PRIVATE LIMITED"),
    ("Trade Name", "Optional", "Seller trade name. Blank = null in the JSON", "TRAVELOGY ONLINE PRIVATE LIMITED"),
    ("Seller Addr1", "Required", "Up to 100 characters", "A4, KRINE VISTA ANAND NAGAR BYE LANE-3 G S ROAD"),
    ("Seller Addr2", "Optional", "Blank = null. If filled: 3 to 100 characters", "DISPUR, KAMRUP METROPOLITAN"),
    ("Seller Location", "Required", "City / town, 3 to 50 characters", "GUWAHATI"),
    ("Seller Pin Code", "Required", "6 digits. RCMIMP: 999999", "781005"),
    ("Seller State", "Required", "2-digit state code (18, 07 ...; 96 for a supplier outside India) or the state name. "
                                 "Must match the first 2 characters of the Seller GSTIN", "18"),
    ("Phone No", "Optional", "Seller phone, 6 to 12 digits. Blank = null", ""),
    ("Email Id", "Optional", "Seller e-mail, 6 to 100 characters, written exactly as typed. Blank = null",
     "accounts@travelogy.in"),
]

NOTES = [
    ("Accepted values - please check them before proceeding", [
        "Supply Type Code: B2B, SEZWP, SEZWOP, EXPWP, EXPWOP, DEXP, RCMDOM, RCMIMP.",
        "Document Type: Tax Invoice or Credit Note (Debit Note is also read).",
        "Reverse Charge: YES or NO in any capitals (blank = No, except RCMDOM / RCMIMP where it is Yes). "
        "The JSON shows Y or N. Yes is only allowed for B2B, SEZ and RCM invoices.",
        "Is_Service: Yes or No. A service line needs an HSN starting with 99; a goods line must not.",
    ]),
    ("Special supply types", [
        "SEZWP / SEZWOP (SEZ) and EXPWP / EXPWOP (export) are always IGST - never CGST/SGST, even when the buyer is in "
        "the seller's state.",
        "SEZWOP and EXPWOP (without payment of tax): IGST may be 0.",
        "Exports: Buyer GSTIN = URP, Buyer State = OTHER COUNTRIES, Buyer Pin Code = 999999 (the JSON then gets Pos and Stcd 96).",
        "EXPWP: the item and invoice totals may include or leave out the tax.",
    ]),
    ("The Seller columns", [
        "The ten Seller columns (Seller GSTIN ... Email Id) decide the seller block of each JSON invoice - whatever is "
        "typed there is written exactly as typed (e-mail capitals included).",
        "Blank optional cells (Trade Name, Seller Addr2, Phone No, Email Id) are written as null. A blank required cell "
        "(GSTIN, Legal Name, Addr1, Location, Pin Code, State) is reported as an error.",
        "Seller State is the 2-digit state code (18, 07 ...) or the state name, and must match the first 2 characters of "
        "the Seller GSTIN.",
        "If the sheet has no Seller columns, or all ten are blank on a normal invoice row, Travelogy's fixed details are "
        "used.",
        "CGST + SGST or IGST is decided by the Seller State versus the place of supply (the buyer's state).",
    ]),
    ("RCMDOM and RCMIMP - reverse-charge self-invoices", [
        "You, the registered recipient, raise the invoice for a purchase from an unregistered supplier (RCMDOM) or an "
        "import of services (RCMIMP). The portal accepts them only for documents dated 15/12/2026 or later.",
        "The Seller columns hold the unregistered SUPPLIER (Seller GSTIN = URP); the Buyer columns hold Travelogy. "
        "'Buyer POS' is the place of supply.",
        "Reverse Charge must be Yes (a blank cell is read as Yes). Document Type is Tax Invoice.",
        "RCMDOM: if the supplier's state and the place of supply are the same, use CGST + SGST; otherwise IGST.",
        "RCMIMP: Seller State = 96, Seller Pin Code = 999999, service HSN (starting 99) and IGST only.",
    ]),
    ("Heading and layout rules", [
        "Row 1 holds the headings exactly as in the sample sheet. Column order does not matter and extra columns are ignored.",
        "One row per invoice line. For an invoice with several lines, repeat the Document Number on each row "
        "with Sl.No. 1, 2, 3 ... and the same buyer details.",
        "An invoice and a credit note may share a number; they are treated separately.",
        "Do not leave the Excel file open with unsaved changes - save it first, then pick it here.",
    ]),
    ("Values that are checked", [
        "Buyer GSTIN: 15 characters, and its first 2 digits must match the Buyer State.",
        "Document Number: unique, up to 16 characters, not starting with 0, / or -. The same number on two different "
        "invoices of the same seller and document type is an error.",
        "Quantity × Unit Price = Gross Amount;  Taxable Value = Gross Amount;  tax = Taxable Value × GST Rate.",
        "Seller and buyer in the same state (e.g. both Assam, GSTIN starts 18): CGST + SGST. Different states: IGST.",
        "Item Total = Taxable + GST + Other Charges (+ Round off);  Total Invoice value must add up too.",
        "Discount, Cess and similar columns are always 0 in the JSON - a value in them is reported as an error.",
    ]),
    ("About the JSON that is created", [
        "Buyer Trade Name / Phone / E-mail (null) and the zero fields are fixed.",
        "Invoices and Credit Notes go into separate files named E-INVOICE_V1_JSON_<TYPE>_<first date>_TO_<last date>.json "
        "and are sorted by Document Number.",
        "A file larger than 2 MB is split into _part1, _part2 ... (the limit can be changed on the screen).",
        "If any invoice has an error, nothing is written - the list shows the Excel row and column to fix. "
        "'Skip invoices that have errors' writes the valid ones.",
    ]),
    ("Portal sign-in", [
        "The CAPTCHA is always typed by you on the portal; the program never presses the final Login.",
        "Save keeps the login encrypted on this PC only - a copied file or program shows blank boxes on another PC.",
    ]),
]
