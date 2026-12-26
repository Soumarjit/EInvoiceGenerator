"""Master codes taken from the 'Master Codes' sheet of JSON_preperation_FormA."""

STATE_CODES = {
    "ANDAMAN AND NICOBAR": "35", "ANDHRA PRADESH": "37", "ARUNACHAL PRADESH": "12",
    "ASSAM": "18", "BIHAR": "10", "CHANDIGARH": "04", "CHHATTISGARH": "22",
    "DADRA AND NAGAR HAVELI": "26", "DELHI": "07", "GOA": "30", "GUJARAT": "24",
    "HARYANA": "06", "HIMACHAL PRADESH": "02", "JAMMU AND KASHMIR": "01",
    "JHARKHAND": "20", "KARNATAKA": "29", "KERALA": "32", "LAKSHADWEEP": "31",
    "LADAKH": "38", "MADHYA PRADESH": "23", "MAHARASHTRA": "27", "MANIPUR": "14",
    "MEGHALAYA": "17", "MIZORAM": "15", "NAGALAND": "13", "ORISSA": "21",
    "PONDICHERRY": "34", "PUNJAB": "03", "RAJASTHAN": "08", "SIKKIM": "11",
    "TAMIL NADU": "33", "TELANGANA": "36", "TRIPURA": "16", "UTTAR PRADESH": "09",
    "UTTARAKHAND": "05", "WEST BENGAL": "19", "OTHER TERRITORY": "97",
    "OTHER COUNTRIES": "96",
    # Common modern spellings that people type in Excel
    "ODISHA": "21", "PUDUCHERRY": "34",
    "DADRA AND NAGAR HAVELI AND DAMAN AND DIU": "26",
    "THE DADRA AND NAGAR HAVELI AND DAMAN AND DIU": "26",
    "DAMAN AND DIU": "26", "NCT OF DELHI": "07",
}
VALID_STATE_CODES = set(STATE_CODES.values())


def state_code_of(text):
    """'ASSAM' -> '18';  18 / '18' / '07' / 7 -> '18' / '07';  unknown or blank -> None."""
    t = str(text if text is not None else "").strip().upper()
    if not t:
        return None
    if t.isdigit():
        code = t.zfill(2)
        return code if code in VALID_STATE_CODES else None
    return STATE_CODES.get(t)

UNIT_CODES = {
    "BAGS": "BAG", "BALE": "BAL", "BUNDLES": "BDL", "BUCKLES": "BKL",
    "BILLION OF UNITS": "BOU", "BOX": "BOX", "BOTTLES": "BTL", "BUNCHES": "BUN",
    "CANS": "CAN", "CUBIC METERS": "CBM", "CUBIC CENTIMETERS": "CCM",
    "CENTIMETERS": "CMS", "CARTONS": "CTN", "DOZENS": "DOZ", "DRUMS": "DRM",
    "GREAT GROSS": "GGK", "GRAMMES": "GMS", "GROSS": "GRS", "GROSS YARDS": "GYD",
    "KILOGRAMS": "KGS", "KILOLITRE": "KLR", "KILOMETRE": "KME", "LITRES": "LTR",
    "MILILITRE": "MLT", "METERS": "MTR", "METRIC TON": "MTS", "NUMBERS": "NOS",
    "OTHERS": "OTH", "PACKS": "PAC", "PIECES": "PCS", "PAIRS": "PRS",
    "QUINTAL": "QTL", "ROLLS": "ROL", "SETS": "SET", "SQUARE FEET": "SQF",
    "SQUARE METERS": "SQM", "SQUARE YARDS": "SQY", "TABLETS": "TBS",
    "TEN GROSS": "TGM", "THOUSANDS": "THD", "TONNES": "TON", "TUBES": "TUB",
    "US GALLONS": "UGS", "UNITS": "UNT", "YARDS": "YDS",
}
VALID_UNIT_CODES = set(UNIT_CODES.values())

# GST slabs the portal knows about; anything else is only a warning (rates change).
KNOWN_GST_RATES = {0, 0.1, 0.25, 0.5, 1, 1.5, 3, 5, 6, 7.5, 12, 18, 28, 40}

YES_VALUES = {"YES", "Y", "TRUE", "1"}
NO_VALUES = {"NO", "N", "FALSE", "0"}

# Supply Type Code (SupTyp) values accepted by the portal
SUPPLY_TYPES = ("B2B", "SEZWP", "SEZWOP", "EXPWP", "EXPWOP", "DEXP", "RCMDOM", "RCMIMP")
SEZ_TYPES = ("SEZWP", "SEZWOP")          # supply to an SEZ unit: always IGST (inter-state)
EXPORT_TYPES = ("EXPWP", "EXPWOP")       # direct export: buyer GSTIN "URP", POS/State 96, PIN 999999, IGST
WOP_TYPES = ("SEZWOP", "EXPWOP")
RCM_TYPES = ("RCMDOM", "RCMIMP")         # recipient-generated self-invoice: RCMDOM domestic, RCMIMP import of services         # "without payment of tax": IGST value may be 0

DOC_TYPE_NAMES = {"TAX INVOICE": "INV", "INV": "INV",
                  "CREDIT NOTE": "CRN", "CRN": "CRN",
                  "DEBIT NOTE": "DBN", "DBN": "DBN"}
DOC_TYPE_ORDER = ["INV", "CRN", "DBN"]
DOC_TYPE_LABELS = {"INV": ("Tax Invoice", "Tax Invoices"),
                   "CRN": ("Credit Note", "Credit Notes"),
                   "DBN": ("Debit Note", "Debit Notes")}
