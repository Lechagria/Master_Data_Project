"""
processor.py
------------
Core logic for reading a ROOT pricing Excel file and generating
the Clean Pricing output rows.

ROOT file structure (per valid sheet):
  - Column A (idx 1): category code ('mu', 'sk', etc.) — may be blank in some files
  - Column B (idx 2): SKU
  - Column C (idx 3): DESCRIPTION
  - Column D (idx 4): RETAIL
  - Column E (idx 5): MP Regular
  - Column F (idx 6): Discounted MP        ← key source column
  - Column G (idx 7): VIP Regular
  - Column H (idx 8): TAXABLE              (formula = F)
  - Column I (idx 9): Discounted VIP       ← key source column
  - Column J (idx 10): TAXABLE VIP         (formula = I)
  - Column K (idx 11): PV                  ← key source column
  - Column L (idx 12): CV                  ← key source column
  - Column M (idx 13): P#5 VIP             (formula = I - H = VIP - MP)
  - Column N (idx 14): P#7 MP              (formula = O = J = I)
  - Column O (idx 15): P#7 VIP             (formula = J = I)
  - Column P (idx 16): P#8 MP              (formula = F)
  - Column Q (idx 17): P#8 VIP             (formula = I)
  - Column R (idx 18): P#9 MP              (formula = P = F)
  - Column S (idx 19): P#9 VIP             (formula = Q = I)
  - Column T (idx 20): SKU CREATED

Clean Pricing output columns:
  Item-Code | Country-Code | Price-Level | Price-1 … Price-9

Price-Level 1 (MP):
  Price-1 = Discounted MP (F)
  Price-2 = PV (K) — rounded
  Price-3 = TAXABLE = Discounted MP (F)
  Price-4 = CV (L)
  Price-5 = 0 (always)
  Price-6 = 0 (always)
  Price-7 = P#7 VIP = Discounted VIP (I)
  Price-8 = P#8 MP  = Discounted MP  (F)
  Price-9 = P#9 MP  = Discounted MP  (F)

Price-Level 3 (VIP):
  Price-1 = Discounted VIP (I)
  Price-2 = PV (K) — rounded
  Price-3 = TAXABLE VIP = Discounted VIP (I)
  Price-4 = CV (L)
  Price-5 = P#5 VIP = Discounted VIP - Discounted MP (I - F)
  Price-6 = 0 (always)
  Price-7 = P#7 VIP = Discounted VIP (I)
  Price-8 = P#8 VIP = Discounted VIP (I)
  Price-9 = P#9 VIP = Discounted VIP (I)
"""

import io
import csv
from openpyxl import load_workbook

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

# 1-based column indices that hold DIRECT numeric values (never formulas)
COL_SKU          = 2   # B
COL_DISC_MP      = 6   # F  — Discounted MP
COL_DISC_VIP     = 9   # I  — Discounted VIP
COL_PV           = 11  # K  — PV
COL_CV           = 12  # L  — CV

# Country code mapping: sheet name → Clean Pricing country code
COUNTRY_MAP = {
    'US':  'USA',
    'CA':  'CAN',
    'AU':  'AUS',
    'EU':  'EUR',
}

OUTPUT_COLUMNS = [
    'Item-Code', 'Country-Code', 'Price-Level',
    'Price-1', 'Price-2', 'Price-3', 'Price-4',
    'Price-5', 'Price-6', 'Price-7', 'Price-8', 'Price-9',
]

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _to_float(val):
    """Safely convert a cell value to float. Formulas and None → 0.0."""
    if val is None:
        return 0.0
    if isinstance(val, str):
        return 0.0  # formula strings like '=F3' can't be resolved here
    try:
        return float(val)
    except (TypeError, ValueError):
        return 0.0


def _round_price(val):
    """Round a float to the nearest integer using standard (half-up) rounding."""
    if val >= 0:
        return int(val + 0.5)
    return int(val - 0.5)


def _is_valid_sheet(ws):
    """
    A valid sheet has 'SKU' at column B (1-based index 2, 0-based index 1)
    somewhere in the first 15 rows.  This excludes helper sheets like Sheet1
    that have a different column layout.
    """
    for row in ws.iter_rows(max_row=15, values_only=True):
        row = list(row)
        # col B is 0-based index 1
        if len(row) >= 2 and row[1] == 'SKU':
            return True
    return False


def _is_table_title(row):
    """
    A table title row has exactly ONE non-None cell and it's a string
    (e.g. 'US - MAKEUP', 'CA - HAIRCARE').
    """
    non_empty = [v for v in row if v is not None]
    return (
        len(non_empty) == 1
        and isinstance(non_empty[0], str)
        and non_empty[0].strip() != ''
    )


def _is_header_row(row):
    """
    A header row has 'SKU' at 0-based index 1 (column B).
    """
    return len(row) >= 2 and row[1] == 'SKU'


def _is_data_row(row):
    """
    A data row has a positive integer/float at 0-based index 1 (column B = SKU).
    """
    if len(row) < 2:
        return False
    sku = row[1]
    return isinstance(sku, (int, float)) and sku > 0


# ---------------------------------------------------------------------------
# Price row builder
# ---------------------------------------------------------------------------

def _build_price_rows(row, country_code, item_code=''):
    """
    Given a padded data row (0-indexed list), return two output rows:
      - Price-Level 1 (MP)
      - Price-Level 3 (VIP)

    All four source values come from direct (non-formula) cells:
      F (idx 5)  = Discounted MP
      I (idx 8)  = Discounted VIP
      K (idx 10) = PV
      L (idx 11) = CV
    """
    disc_mp  = _to_float(row[5])   # col F
    disc_vip = _to_float(row[8])   # col I
    pv       = _to_float(row[10])  # col K
    cv       = _to_float(row[11])  # col L

    rmp  = _round_price(disc_mp)
    rvip = _round_price(disc_vip)
    rpv  = _round_price(pv)
    rcv  = _round_price(cv)
    rp5  = _round_price(disc_vip - disc_mp)

    mp_row = [
        item_code, country_code, 1,
        rmp,   # Price-1: Discounted MP
        rpv,   # Price-2: PV
        rmp,   # Price-3: TAXABLE = Discounted MP
        rcv,   # Price-4: CV
        0,     # Price-5: always 0
        0,     # Price-6: always 0
        rvip,  # Price-7: P#7 MP → P#7 VIP → Discounted VIP
        rmp,   # Price-8: P#8 MP → Discounted MP
        rmp,   # Price-9: P#9 MP → Discounted MP
    ]

    vip_row = [
        item_code, country_code, 3,
        rvip,  # Price-1: Discounted VIP
        rpv,   # Price-2: PV
        rvip,  # Price-3: TAXABLE VIP = Discounted VIP
        rcv,   # Price-4: CV
        rp5,   # Price-5: P#5 VIP = Discounted VIP - Discounted MP
        0,     # Price-6: always 0
        rvip,  # Price-7: P#7 VIP → Discounted VIP
        rvip,  # Price-8: P#8 VIP → Discounted VIP
        rvip,  # Price-9: P#9 VIP → Discounted VIP
    ]

    return mp_row, vip_row


# ---------------------------------------------------------------------------
# Main processor
# ---------------------------------------------------------------------------

def process_file(file_bytes):
    """
    Read a ROOT pricing Excel file and produce Clean Pricing output rows.

    Parameters
    ----------
    file_bytes : bytes
        Raw bytes of the uploaded .xlsx file.

    Returns
    -------
    all_rows : list
        Mixed list of:
          - list[str/int]  → a data row
          - None           → an empty separator row between tables
    skipped_sheets : list[str]
        Sheet names that were skipped (non-standard structure).
    stats : dict
        Processing statistics.
    """
    wb = load_workbook(io.BytesIO(file_bytes), data_only=True, read_only=True)

    all_rows      = []
    skipped_sheets = []
    total_skus    = 0
    total_tables  = 0
    processed_sheets = []

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]

        if not _is_valid_sheet(ws):
            skipped_sheets.append(sheet_name)
            continue

        processed_sheets.append(sheet_name)
        country_code  = COUNTRY_MAP.get(sheet_name.upper(), sheet_name.upper())
        is_first_table_in_sheet = True

        for raw_row in ws.iter_rows(values_only=True):
            # Work with a padded list for safe index access
            row = list(raw_row)
            while len(row) < 20:
                row.append(None)

            non_empty = [v for v in row if v is not None]

            # ── Empty row: skip (table boundaries detected via title rows) ──
            if not non_empty:
                continue

            # ── Table title row (e.g. 'US - MAKEUP') ───────────────────────
            if _is_table_title(row):
                if not is_first_table_in_sheet:
                    # Add separator between tables
                    if all_rows and all_rows[-1] is not None:
                        all_rows.append(None)
                is_first_table_in_sheet = False
                total_tables += 1
                continue

            # ── Header row: skip ────────────────────────────────────────────
            if _is_header_row(row):
                continue

            # ── Data row ────────────────────────────────────────────────────
            if _is_data_row(row):
                mp_row, vip_row = _build_price_rows(row, country_code)
                all_rows.append(mp_row)
                all_rows.append(vip_row)
                total_skus += 1

        # Add separator between sheets
        if all_rows and all_rows[-1] is not None:
            all_rows.append(None)

    # Strip trailing separator
    while all_rows and all_rows[-1] is None:
        all_rows.pop()

    stats = {
        'total_skus':        total_skus,
        'total_tables':      total_tables,
        'total_output_rows': sum(1 for r in all_rows if r is not None),
        'processed_sheets':  processed_sheets,
    }

    return all_rows, skipped_sheets, stats


# ---------------------------------------------------------------------------
# CSV export
# ---------------------------------------------------------------------------

def rows_to_csv(all_rows):
    """
    Convert processed rows to UTF-8 CSV bytes.
    None entries become empty rows (table separators).
    """
    buf = io.StringIO()
    writer = csv.writer(buf, lineterminator='\n')
    writer.writerow(OUTPUT_COLUMNS)
    for row in all_rows:
        writer.writerow(row if row is not None else [])
    return buf.getvalue().encode('utf-8')
