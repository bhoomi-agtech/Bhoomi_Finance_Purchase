"""
Bhoomi GRN Tool — Purchase Import, doc 3
(3.Purchase_Import_Workflow.docx: "GRN Consolidation & Zoho Upload
Workflow", non-registered vendor purchases, Odoo -> Zoho).

Read-only against Odoo/Zoho (search_read / GET only). Two stages,
matching the real workbook's own two-stage design (Reconcile -> Import
-> [manual correction] -> Upload, traced back to this doc earlier this
session from a real live file):

  build_import_rows() / write_import_output()
      Doc 3 Phases 1-3 (Steps 1-11). Starts from the same Odoo data as
      reconciliation_core.build_reconciliation() (literally calls it -
      no separate Odoo query logic duplicated), filtered to
      non-registered vendors (no GST match). This is meant to be
      REVIEWED before the next stage - see "Left deliberately manual"
      below for exactly what a person should check here.

  build_upload_rows() / write_upload_output()
      Doc 3 Phases 4-5 (Steps 12-20) - reads back the (possibly
      manually-corrected) Import file, computes rounding adjustments,
      and produces the final Zoho Bill-upload-ready rows. Step 21 (the
      actual upload into Zoho) is NEVER done here - this only writes the
      file; a person uploads it through Zoho's own import screen. Same
      boundary as doc 1's Bill creation and doc 2's V-Z columns - a real
      write into a live financial system stays manual, always.

Eliminated entirely, not built (doc 3 Phase 2, Steps 4-5 - pulling GRN
data warehouse by warehouse across all 8 Odoo warehouses and
consolidating the exports): this whole phase exists only to work around
Odoo's UI not offering a single "all warehouses" Receipts view. A
single API query already covers every warehouse in one call - there's
no multi-export consolidation problem to automate around, so nothing
here corresponds to Steps 4-5 at all.

Left deliberately manual, not guessed:
  - Vendor name correction (Step 10): if the Odoo vendor name has no
    exact match in Zoho's contact list, the Zoho-side name is left
    BLANK for a person to find and enter - never fuzzy-matched or
    guessed. Doc 3's own text frames this as a human lookup ("manually
    find the correct corresponding name"), same as doc 2's Vendor Inv
    No./Amt columns.
  - SKU correction against Zoho's own Item master (Step 11): NOT
    automated. This needs a Zoho *Items* API call that hasn't been
    verified live (only Contacts has been, for GST/vendor names) - the
    SKU Code used here is parsed directly from Odoo's own product name
    (the bracketed prefix, e.g. "[LAFN] Ladies Finger" -> "LAFN"), which
    is an ASSUMPTION that this matches Zoho's own SKU naming exactly -
    flagged here rather than silently trusted, same treatment as
    Reconciliation's Date/Product Category fields before their first
    real test.
  - Conversion factor (Step 9, e.g. BOGO: Odoo pieces -> Zoho kg,
    factor 0.6): genuine business data with no API source found for it
    (not a computable value, not stored in Odoo or Zoho contacts/GST
    data) - confirmed directly with the user, who explicitly wanted
    registration status checked live rather than from a file (now is,
    via Zoho GST - see below) but agreed this one field has nowhere
    else to come from. Taken as an optional file input - the team's own
    real conversion file, same "file fallback for a real data gap"
    pattern as GST before Zoho was connected. See
    load_conversion_lookup()'s own docstring for the full history of
    getting this file's real structure right (it changed twice) - key
    is (SKU, UOM) if the file has a UOM column, SKU alone if it
    doesn't, and the factor is Odoo/Zoho as a RATIO, not either column's
    raw value alone. Left blank (Converted Quantity/Price = the Odoo
    originals, unconverted) if no matching row is found, never guessed.
  - Vendor registration status IS checked systematically, live, from
    Zoho's own Contacts GST field (gst_no) - never from any lookup
    file, even when the conversion file being used also happens to
    carry its own "Registered Vendors" sheet (confirmed real case -
    "Conversion & Vendor final.xlsx"). load_conversion_lookup()
    deliberately never reads that sheet, on purpose - see its docstring.
"""

import math
import re
from datetime import datetime

import openpyxl
from openpyxl.styles import Alignment, Font

import grn_core as gc
import reconciliation_core as rc

NUMERIC_TOLERANCE = gc.VALUE_DIFF_TOLERANCE


class PurchaseImportError(Exception):
    """Message safe to show a non-technical user."""


def _split_sku_and_name(product_display):
    """'[LAFN] Ladies Finger' -> ('LAFN', 'Ladies Finger'). If the
    product name doesn't follow the "[CODE] Name" pattern (unexpected,
    but not something to crash over), returns (None, the full string) -
    flagged via the None SKU rather than guessing one."""
    if not product_display:
        return None, None
    s = product_display.strip()
    if s.startswith("[") and "]" in s:
        code, _, rest = s[1:].partition("]")
        return code.strip(), rest.strip()
    return None, s


def _parse_leading_number(v):
    """Some real conversion-file cells are text like "2 Pcs" or "5 pcs"
    instead of a plain number - extracts the leading numeric part.
    Returns None if nothing numeric is found (never guesses a value)."""
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        m = re.match(r"\s*(\d+(?:\.\d+)?)", v)
        if m:
            return float(m.group(1))
    return None


def load_conversion_lookup(path):
    """Reads the team's real conversion-factor file - grounded against
    TWO real versions of it seen so far (an original "Conversion
    List.xlsx" with a UOM column and multiple rows per SKU, and a
    revised "Conversion & Vendor final.xlsx" - see NOTES_technical.md
    for why the revision exists - with one row per SKU and no UOM
    column at all). Handles both shapes rather than assuming either:

      - The header row is located by scanning (not assumed to be row 1
        - the original file has a title row above it), and searches
        EVERY sheet in the workbook, not just the active one - this
        naturally skips a "Registered Vendors" sheet some versions of
        this file also carry (no sku/zoho/odoo headers there to match),
        which is deliberate: vendor registration status is decided
        systematically from live Zoho GST data elsewhere in this
        module, never from a lookup sheet, even one sitting right next
        to the conversion data in the same file.
      - UOM is used as part of the key, (SKU, UOM), ONLY if a UOM column
        actually exists in this particular file - some real SKUs are
        genuinely ordered in more than one unit with a different factor
        each (confirmed via "Parsley"/PARS in the original file). If no
        UOM column is found, keys on SKU alone.
      - The FACTOR is Odoo / Zoho - a RATIO, not the "Odoo" column's raw
        value alone (an earlier version of this function used the raw
        Odoo value and got the right number for the wrong reason - see
        NOTES_technical.md). Confirmed against doc 3's own worked
        example, in the revised file: BOGO/Bottle gourd has Zoho=1000,
        Odoo=600 - only the RATIO (600/1000=0.6) matches doc 3's stated
        factor of 0.6; the raw Odoo value (600) does not.
      - Cell values can be text like "2 Pcs" instead of a plain number
        (seen in the revised file) - parsed via _parse_leading_number()
        rather than skipped or crashed on.

    Returns {(sku upper, uom lower-stripped) or sku upper alone: factor}."""
    wb = openpyxl.load_workbook(path, data_only=True)

    wanted = ["sku", "zoho", "odoo"]
    ws = header_row = colmap = None
    for sheet_name in wb.sheetnames:
        candidate = wb[sheet_name]
        for r in range(1, 6):
            row_map = {}
            for c in range(1, candidate.max_column + 1):
                v = candidate.cell(row=r, column=c).value
                if v:
                    row_map[str(v).strip().lower()] = c
            if all(h in row_map for h in wanted):
                ws, header_row, colmap = candidate, r, row_map
                break
        if ws:
            break

    if not ws:
        raise PurchaseImportError(
            "Could not find SKU, Zoho, and Odoo columns in any sheet of that "
            "file (checked the first 5 rows of each) - is this the right file?"
        )

    sku_col = colmap["sku"]
    uom_col = colmap.get("uom")  # optional - see docstring
    zoho_col = colmap["zoho"]
    odoo_col = colmap["odoo"]

    lookup = {}
    for row in range(header_row + 1, ws.max_row + 1):
        sku = ws.cell(row=row, column=sku_col).value
        zoho_val = _parse_leading_number(ws.cell(row=row, column=zoho_col).value)
        odoo_val = _parse_leading_number(ws.cell(row=row, column=odoo_col).value)
        if not (sku and zoho_val and odoo_val):
            continue
        factor = odoo_val / zoho_val
        key = str(sku).strip().upper()
        if uom_col:
            uom = ws.cell(row=row, column=uom_col).value
            if not uom:
                continue
            key = (key, str(uom).strip().lower())
        lookup[key] = factor
    return lookup


# Index into reconciliation_core.RECONCILE_HEADERS's row shape - reused
# directly rather than re-deriving the same Odoo join.
_RC_PO_NO, _RC_CATEGORY, _RC_DATE, _RC_VENDOR, _RC_PRODUCT = 0, 1, 2, 3, 4
_RC_UOM, _RC_ORDERED_QTY, _RC_UNIT_PRICE = 6, 7, 8
_RC_RECEIVED_QTY, _RC_INVOICED_QTY = 10, 12
_RC_INVOICE_PRICE, _RC_INVOICE_VALUE = 14, 15
_RC_GST = 28


def build_import_rows(from_date, to_date, gst_lookup=None, conversion_lookup=None, zoho_vendor_names=None, log=print):
    conversion_lookup = conversion_lookup or {}
    zoho_vendor_names = zoho_vendor_names or []
    zoho_vendor_by_lower = {n.strip().lower(): n for n in zoho_vendor_names}

    log("Pulling PO/GRN/Invoice data (same as Purchase Reconciliation) ...")
    # gst_lookup MUST be the real one here, not None - Phase 1's whole
    # point is filtering to vendors with NO GST match, which is only
    # meaningful if a real lookup was actually attempted per row. Same
    # Zoho-live-or-file lookup Tab 3 uses for its own GST column, passed
    # straight through and reused here to decide the filter below.
    recon_rows = rc.build_reconciliation(from_date, to_date, gst_lookup=gst_lookup, log=log)
    log(f"{len(recon_rows)} PO line(s) in the period.")

    rows = []
    skipped_registered = 0
    for r in recon_rows:
        if r[_RC_GST]:  # has a GST match -> registered vendor -> out of scope for doc 3
            skipped_registered += 1
            continue

        sku_code, product_name = _split_sku_and_name(r[_RC_PRODUCT])
        # Key is (SKU, UOM) together, not SKU alone - the same SKU has a
        # different conversion row per UOM it can be ordered in (see
        # load_conversion_lookup()'s docstring - confirmed via the real
        # file's own repeated "Parsley"/PARS rows, one per UOM).
        # load_conversion_lookup() keys on (SKU, UOM) if the file had a
        # UOM column, or SKU alone if it didn't - try both shapes here
        # rather than needing to know in advance which file was loaded.
        sku_upper = (sku_code or "").upper()
        conversion_factor = conversion_lookup.get((sku_upper, str(r[_RC_UOM] or "").strip().lower()))
        if conversion_factor is None:
            conversion_factor = conversion_lookup.get(sku_upper)

        invoiced_qty = r[_RC_INVOICED_QTY] or 0
        invoice_price = r[_RC_INVOICE_PRICE] or 0
        if conversion_factor:
            converted_qty = round(invoiced_qty * conversion_factor, 4)
            converted_price = round(invoice_price / conversion_factor, 4) if conversion_factor else None
        else:
            converted_qty = None
            converted_price = None

        vendor_odoo = r[_RC_VENDOR]
        vendor_zoho = zoho_vendor_by_lower.get((vendor_odoo or "").strip().lower())
        vendor_status = "OK" if vendor_zoho else "Needs manual correction - not found in Zoho"

        rows.append([
            r[_RC_PO_NO], r[_RC_CATEGORY], r[_RC_DATE], vendor_odoo, vendor_zoho, vendor_status,
            r[_RC_PRODUCT], product_name, sku_code, r[_RC_UOM],
            r[_RC_ORDERED_QTY], r[_RC_UNIT_PRICE], r[_RC_RECEIVED_QTY],
            invoiced_qty, invoice_price, r[_RC_INVOICE_VALUE],
            conversion_factor, converted_qty, converted_price,
        ])

    log(f"{skipped_registered} registered-vendor line(s) excluded (out of scope for doc 3).")
    log(f"{len(rows)} non-registered-vendor line(s) remain.")
    return rows


IMPORT_HEADERS = [
    "PO No", "Category", "Date", "Vendor (Odoo)", "Vendor (Zoho)", "Vendor Match Status",
    "Product", "Product Name", "SKU Code", "UOM",
    "Ordered Quantity", "Unit Price", "Received Quantity",
    "Invoiced Quantity", "Invoice Price", "Invoice Value",
    "Conversion Factor", "Converted Quantity", "Converted Price",
]
IMPORT_MONEY_COLUMNS = {11, 14, 15, 18}
IMPORT_DATE_COLUMNS = {2}


def write_import_output(rows, output_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Import"
    ws.append(IMPORT_HEADERS)
    for c in ws[1]:
        c.font = gc.HEADER_FONT
        c.alignment = Alignment(horizontal="center")

    for row in rows:
        ws.append(row)
        row_idx = ws.max_row
        for col_idx, c in enumerate(ws[row_idx]):
            c.font = gc.BODY_FONT
            if col_idx in IMPORT_MONEY_COLUMNS and isinstance(c.value, (int, float)):
                c.number_format = gc.MONEY_FORMAT
            elif col_idx in IMPORT_DATE_COLUMNS and c.value is not None:
                c.number_format = rc.RECONCILE_DATE_FORMAT  # same real-sheet-confirmed DD-MM-YYYY as Tab 3

    widths = {"A": 12, "B": 10, "C": 12, "D": 26, "E": 26, "F": 30,
              "G": 24, "H": 20, "I": 10, "J": 8,
              "K": 12, "L": 10, "M": 12, "N": 12, "O": 10, "P": 12,
              "Q": 12, "R": 14, "S": 12}
    for col_letter, width in widths.items():
        ws.column_dimensions[col_letter].width = width
    ws.freeze_panes = "A2"
    wb.save(output_path)


def _round_half_up(x):
    # Doc 3 Step 15's own described rule - "round up first, then correct
    # to round-down if the overshoot exceeds 0.5" - is mathematically
    # identical to standard round-half-up for any non-negative value
    # (ceil(v) - v > 0.5  <=>  fractional part < 0.5  <=>  round down is
    # correct), just described as a two-step manual Excel process rather
    # than naming the rounding rule directly. Implemented directly here,
    # NOT via Python's built-in round() - that uses round-half-TO-EVEN
    # (banker's rounding), which disagrees with this rule on an exact
    # .5 case (doc 3's rule always rounds .5 up; Python's round(0.5) is
    # 0, round(2.5) is 2). math.floor(x + 0.5) gives the doc's actual
    # rule for x >= 0, which every quantity/value here always is.
    return math.floor(x + 0.5)


def build_upload_rows(import_path, log=print):
    """Reads back an Import file (possibly hand-corrected after
    write_import_output()) and produces the final Zoho Bill-upload rows.
    Quantity and Rate are written unrounded; the rounding adjustment is
    computed once per PO (on the true, unrounded PO total) and placed
    on that PO's last line only - see the comments below for the real
    Adj-sheet mechanism this was verified against. See module docstring
    for why Step 21 (the actual Zoho upload) is never done here."""
    log(f"Reading Import file: {import_path}")
    wb = openpyxl.load_workbook(import_path, data_only=True)
    ws = wb.active

    header_row = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=1, column=c).value
        if v:
            header_row[str(v).strip().lower()] = c

    required = ["po no", "vendor (zoho)", "product name", "sku code", "invoiced quantity", "invoice price"]
    missing = [h for h in required if h not in header_row]
    if missing:
        raise PurchaseImportError(
            f"This doesn't look like an Import file - missing column(s): {', '.join(missing)}. "
            "Build the Import file first (above), optionally correct it, then use it here."
        )

    lines = []
    for r in range(2, ws.max_row + 1):
        def get(col_name):
            idx = header_row.get(col_name)
            return ws.cell(row=r, column=idx).value if idx else None

        po = get("po no")
        if not po:
            continue
        qty = get("converted quantity") or get("invoiced quantity") or 0
        price = get("converted price") or get("invoice price") or 0
        lines.append({
            "po": po, "date": get("date"), "vendor": get("vendor (zoho)") or get("vendor (odoo)"),
            "product_name": get("product name"), "sku": get("sku code"),
            "qty": qty, "price": price,
        })

    log(f"{len(lines)} line(s) read.")

    # Per-PO rounding adjustment (doc 3 Steps 14-15's Adj pivot),
    # verified line-for-line against the real "Purchase Reconciliation
    # 19.08.26.xlsx" Upload/Adj sheets (2026-08-30) - see
    # NOTES_technical.md for the full worked trace. Ground truth found
    # there, corrected from an earlier wrong assumption:
    #   - Quantity and Rate are NEVER rounded - the real Upload sheet's
    #     own Quantity column has plenty of decimals (e.g. 632.4, 218.5).
    #     Confirms the user's own description exactly: "Rounding off
    #     does not happen at Quantity or at Rate cols."
    #   - Value = Quantity x Rate, computed with the TRUE (unrounded)
    #     Quantity - this is the real Value column's own live formula
    #     (=+L*M), not a separately-rounded number.
    #   - The Adj sheet is a pivot of that Value column, summed PER PO
    #     ("Sum of Value"), THEN rounded once at the PO-total level
    #     (round-half-up) - NOT each line rounded and summed
    #     separately, and NOT compared against doc 2's Invoice Value
    #     (a different field that isn't guaranteed to equal
    #     Quantity x Rate once a conversion factor is involved).
    #     Adjustment = rounded PO total - true PO total.
    po_true_totals = {}
    for l in lines:
        true_value = l["qty"] * l["price"]
        po_true_totals[l["po"]] = po_true_totals.get(l["po"], 0) + true_value

    # rounded - true (NOT true - rounded) - matches the real Adj sheet's
    # own sign convention: P66019 (true 23907.5 -> rounded 23908) shows
    # diff +0.5; P64426 (true 403.2 -> rounded 403) shows diff -0.2.
    adjustment_by_po = {
        po: round(_round_half_up(total) - total, 2)
        for po, total in po_true_totals.items()
    }

    # Every real multi-line PO checked (P66286, P66262, P66260, P66223)
    # has Adjustment=0 on every line except the LAST one for that PO,
    # which carries the whole PO's adjustment (confirmed via the real
    # cell formulas: earlier lines are a literal 0, only the last line
    # has =+VLOOKUP(...)). Assign it to the last occurrence of each PO
    # by pre-counting how many lines each PO has.
    po_line_count = {}
    for l in lines:
        po_line_count[l["po"]] = po_line_count.get(l["po"], 0) + 1

    seen_count_for_po = {}
    upload_rows = []
    for l in lines:
        po = l["po"]
        seen_count_for_po[po] = seen_count_for_po.get(po, 0) + 1
        is_last_line_for_po = seen_count_for_po[po] == po_line_count[po]
        adjustment = adjustment_by_po.get(po, 0.0) if is_last_line_for_po else 0.0
        # Rate is written at FULL precision, not pre-rounded to 2 dp -
        # matches the real Upload sheet, which stores Rate unrounded
        # (e.g. a real 33.333... rate displays as "33.33" only via cell
        # formatting) and computes Value from that same full-precision
        # Rate. Pre-rounding Rate here would make this row's own printed
        # Value not equal its own printed Quantity x Rate, and would
        # drift the adjustment maths above out of sync with what's shown.
        value = l["qty"] * l["price"]
        upload_rows.append([
            l["date"], po, "Draft", "Unregistered Business",
            l["vendor"], l["product_name"], l["sku"],
            l["qty"], l["price"], value, adjustment,
        ])

    zero_adj = sum(1 for r in upload_rows if r[10] == 0)
    log(f"{len(upload_rows)} row(s) built. {zero_adj} with a zero adjustment (doc 3 Step 18 would filter these before upload).")
    return upload_rows


# Matches the real "Upload" sheet's own columns (traced back to doc 3 -
# see reconciliation_core.py's earlier investigation notes), minus the
# columns that were empty/constant on every real row checked
# (Transaction Posting Date, Is Inclusive Tax, Location Name, Account) -
# kept to the columns that actually vary per line. Value IS included
# (real header order: ... Quantity, Rate, Value, Adjustment) even though
# Zoho itself computes Value on import from Quantity x Rate - it's here
# so a person reviewing this file before upload can see it directly,
# same as the real reference file does, rather than having to multiply
# by hand.
UPLOAD_HEADERS = [
    "Bill Date", "Bill Number", "Bill Status", "GST Treatment",
    "Vendor Name", "Item Name", "SKU", "Quantity", "Rate", "Value", "Adjustment",
]
UPLOAD_MONEY_COLUMNS = {7, 8, 9, 10}
UPLOAD_DATE_COLUMNS = {0}


def write_upload_output(rows, output_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Zoho Upload"
    ws.append(UPLOAD_HEADERS)
    for c in ws[1]:
        c.font = gc.HEADER_FONT
        c.alignment = Alignment(horizontal="center")

    for row in rows:
        ws.append(row)
        row_idx = ws.max_row
        for col_idx, c in enumerate(ws[row_idx]):
            c.font = gc.BODY_FONT
            if col_idx in UPLOAD_MONEY_COLUMNS and isinstance(c.value, (int, float)):
                c.number_format = gc.MONEY_FORMAT
            elif col_idx in UPLOAD_DATE_COLUMNS and c.value is not None:
                c.number_format = rc.RECONCILE_DATE_FORMAT

    widths = {"A": 12, "B": 12, "C": 10, "D": 22, "E": 26, "F": 24, "G": 10, "H": 10, "I": 10, "J": 12, "K": 12}
    for col_letter, width in widths.items():
        ws.column_dimensions[col_letter].width = width
    ws.freeze_panes = "A2"
    wb.save(output_path)
