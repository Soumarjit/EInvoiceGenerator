"""Fixed values that appear in every generated invoice.

Everything the accounts team told us is *constant* lives here, in one place,
so a change (new office address, new e-mail) is a one-line edit.
"""

SCHEMA_VERSION = "1.1"

# Government e-Invoice portal (shown as a clickable button in the window header)
PORTAL_URL = "https://einvoice1.gst.gov.in/"

# --- Transaction details (TranDtls) -------------------------------------------------
TAX_SCHEME = "GST"
# Supply type is read per invoice from the sheet (B2B, SEZWP, SEZWOP, EXPWP, EXPWOP, DEXP).
DEFAULT_SUPPLY_TYPE = "B2B"      # used only if the sheet has no Supply Type Code column at all
IGST_ON_INTRA = "N"
# Reverse Charge is read per invoice from the Excel sheet (Yes -> "Y", No/blank -> "N").
DEFAULT_REVERSE_CHARGE = "N"
ECOM_GSTIN = None             # -> null

# --- Document details (DocDtls) -----------------------------------------------------
# Document type is read per invoice: Tax Invoice -> INV, Credit Note -> CRN, Debit Note -> DBN.
DEFAULT_DOC_TYPE = "INV"      # used only if the sheet has no Document Type column at all

# --- Seller details (SellerDtls) - always Travelogy ---------------------------------
SELLER_STATE_CODE = "18"
SELLER = {
    "Gstin": "18AAKCT8462E1ZY",
    "LglNm": "TRAVELOGY ONLINE PRIVATE LIMITED",
    "TrdNm": "TRAVELOGY ONLINE PRIVATE LIMITED",
    "Addr1": "A4, KRINE VISTA ANAND NAGAR BYE LANE-3 G S ROAD",
    "Addr2": "DISPUR, KAMRUP METROPOLITAN",
    "Loc": "GUWAHATI",
    "Pin": 781005,
    "Stcd": SELLER_STATE_CODE,
    "Ph": None,
    "Em": "accounts@travelogy.in",
}

# --- Buyer fields that are always null ---------------------------------------------
# Buyer Trade Name (TrdNm), Phone (Ph) and E-mail (Em) are always null.

# --- Item / value fields that are always 0 -----------------------------------------
# Discount, PreTaxVal, CesRt, CesAmt, CesNonAdvlAmt, StateCesRt, StateCesAmt,
# StateCesNonAdvlAmt (item level); CesVal, StCesVal, Discount, OthChrg (invoice level).
#
# NOTE: CgstAmt / SgstAmt are 0 for every inter-state invoice.  For an intra-state
# invoice (buyer GSTIN starts with 18, same as the seller) GST law requires CGST+SGST,
# so those two are read from the Excel sheet instead of being forced to 0.

# --- Limits ------------------------------------------------------------------------
DEFAULT_MAX_FILE_MB = 2.0     # e-Invoice portal: JSON payload must not exceed 2 MB
# RCMDOM / RCMIMP (recipient-generated self-invoices under reverse charge): the portal accepts such
# documents only when dated on or after 15 Dec 2026 (mandatory from 1 Jan 2027).
RCM_FIRST_DATE = (2026, 12, 15)
MIN_DOC_DATE = (2020, 10, 1)  # IRN requests before 01/10/2020 are rejected
