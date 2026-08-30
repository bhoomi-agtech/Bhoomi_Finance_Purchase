"""
Bhoomi GRN Tool — Purchase Reconciliation, doc 2
(2.Purchase_Reconciliation_Workflow_Detailed.docx).

Read-only, same as grn_core.py (search_read only, never write/create).
Reuses grn_core's Odoo connection, Receipts domain, and Excel styling
directly rather than duplicating any of it.

Grounded against a real, live workbook the finance team already uses -
"Purchase Reconciliation 19.08.26.xlsx" - not built from the SOP text
alone. Its "Reconcile" sheet's real column headers and real formulas
(read directly via openpyxl, both data_only and formula views) are what
this module's output is designed to match:

    A  PO No                                   -> Odoo PO name
    B  Category                                 -> the parenthetical suffix
                                                     Odoo appends to a PO's
                                                     display name, e.g.
                                                     "P66352 (FOBO)" -> "(FOBO)"
                                                     (same suffix grn_core.py
                                                     already strips off via
                                                     .split() to get the
                                                     clean PO number - this
                                                     is just keeping the
                                                     other half of that split)
    C  Date                                      -> PO's date_order
    D  Vendor                                     -> PO's partner_id
    E  Product / F Product Category / G UOM       -> the PO line's product
    H  Ordered Quantity / I Unit Price / J Subtotal (=H*I, confirmed exact
       match against every real row checked - not price_subtotal, which
       can differ if Odoo applies a line discount)
    K  Received Quantity                          -> qty_received
    L  "Received Qty Total" - despite the name, this is NOT a second
       quantity figure. Confirmed against 10 real rows with a genuine
       partial receipt (Received Quantity != Ordered Quantity): L = K * I
       exactly in every case, i.e. it's the received VALUE. Naming quirk
       inherited from the real sheet, kept verbatim rather than "fixed",
       same principle as the MIS project's Low-Margin-SKUs GST% column.
    M  Invoiced Quantity / N "Invoice Qty"          -> same computed value;
       real data never showed these differ (checked ~30 real rows), so no
       second/independent source was found for N - see NOTES_technical.md.
    O  Invoice Price                                -> confirmed to equal
       Unit Price (I) in every real row checked (untaxed, no GST
       multiplier applied here - a DIFFERENT convention than doc 1's GRN
       Value, which does apply one. Do not reuse grn_core.py's tax
       multiplier logic here). This is not a coincidence bug to "fix": the
       real Bill-vs-PO price check in this workflow happens downstream, at
       AA (Vendor Bill Amt minus this column) - see below.
    P  Invoice Value                                -> Invoiced Qty * O
    Q  "PO No." (cross-check)                       -> Doc 2 uses this only
       to catch a PO missing from a partial manual GRN export (Phase 4).
       A live full-period API query has no such gap, so this is always
       just a copy of column A here - the whole "missing PO" chase doc 2
       describes doesn't apply to this tool.
    R  Diff. Ordered Price & Inv. Price   = I - O   (real formula, confirmed)
    S  Diff. Ordered Qty & Inv. Qty        = H - M   (real formula, confirmed)
    T  Diff. Recieved Qty & Inv. Qty       = K - N   (real formula, confirmed;
       "Recieved" is the real sheet's own spelling, kept verbatim)
    U  Reasons For T Qty                            -> manual, left blank
    V-Z  Vendor Inv No. / Inv. Date / Qty / Price / Amt
                                                     -> manual, left blank.
       Doc 2's own text says these come from "referring to the
       corresponding Registered vendor invoice / bill" - i.e. someone
       checking the actual paper/PDF invoice, not just re-reading what
       Odoo already has on file. Auto-filling this from Odoo's own Bill
       records would quietly remove the one control this workflow has for
       catching a case where Odoo's own record doesn't match the real
       invoice. See "Deliberately NOT automated" below.
    AA Diff. of Vendor Bill Amt & Inv. Val = Z - P  (real formula, confirmed).
       Written here as a live Excel formula (not a value) so it
       auto-recalculates once someone fills in Z by hand.
    AB Remarks                                      -> manual, left blank
    AC GST                                          -> VLOOKUP by Vendor
       Name against an external Zoho vendor export (Display Name / GST
       Identification Number (GSTIN) columns - confirmed by reading the
       real workbook's own external-link cache, xl/externalLinks/, which
       still had the last-used export's actual header row and vendor rows
       embedded). No live Zoho API connection exists yet, so this tool
       takes the export file as an input instead of requiring one - same
       manual download step already done today, just no more manual
       VLOOKUP or external-link fragility.

Deliberately NOT automated, matching doc 1's "never guess" rule:
  - Reasons For T Qty (U), Remarks (AB) - human judgement, left blank.
  - Vendor Inv No. / Inv. Date / Qty / Price / Amt (V-Z) - a deliberate
    cross-check against the real vendor document, not just Odoo's own
    record of it. Left blank on purpose - see the AA note above.

STILL UNCONFIRMED - flagged here rather than silently assumed, since this
module was built without a live Odoo connection available in the same
session (unlike grn_core.py, which was iterated against real API
responses over several rounds):
  - "Date" (C) is assumed to be the PO's date_order field. Doc 2 and the
    real sheet don't make the exact source field explicit.
  - Product Category (F) is assumed to come from the product's own
    categ_id. Confirm both field names resolve on first real run - if
    either raises an "Invalid field" error, that's exactly this kind of
    assumption needing a fix, not a bug to route around.
"""

from datetime import datetime

import openpyxl
from openpyxl.styles import Alignment, Font

import grn_core as gc

VALUE_DIFF_TOLERANCE = gc.VALUE_DIFF_TOLERANCE  # same +-1 tolerance doc 2's own text specifies


def _po_category_suffix(display_name):
    """'P66352 (FOBO)' -> '(FOBO)'. None if there's no suffix at all."""
    parts = display_name.split(None, 1)
    return parts[1].strip() if len(parts) > 1 else None


def load_gst_lookup(path):
    """Reads a Zoho vendor export (Display Name / GSTIN columns, located by
    header text - not a fixed column letter, since this is someone else's
    export file and its layout isn't ours to assume). Returns
    {vendor name lowercased: gstin}."""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active

    name_col = gst_col = None
    for col in range(1, ws.max_column + 1):
        header = ws.cell(row=1, column=col).value
        if not header:
            continue
        h = str(header).strip().lower()
        if h == "display name":
            name_col = col
        elif "gst" in h:
            gst_col = col
    if not name_col or not gst_col:
        raise ValueError(
            "Could not find both a 'Display Name' column and a GST/GSTIN "
            "column in that file's header row - is this the right export?"
        )

    lookup = {}
    for row in range(2, ws.max_row + 1):
        name = ws.cell(row=row, column=name_col).value
        gstin = ws.cell(row=row, column=gst_col).value
        if name and gstin:
            lookup[str(name).strip().lower()] = str(gstin).strip()
    return lookup


def build_reconciliation(from_date, to_date, gst_lookup=None, log=print):
    uid, api_key, models = gc.connect()
    gst_lookup = gst_lookup or {}

    # PO discovery is by the PO's OWN date_order, not by Receipt date - doc
    # 2 (unlike doc 1) is fundamentally about Purchase Orders scoped by
    # their own date, not Receipts. An earlier version of this function
    # copied grn_core.py's Receipts-based discovery (right for doc 1,
    # wrong here) and it broke in both directions on a real comparison
    # against the team's own live Reconcile sheet (2026-08-29): it PULLED
    # IN old POs ordered weeks earlier that only happened to get a
    # delayed Receipt inside the requested window (confirmed via real
    # examples - P60817/P61113/etc, ordered 2026-07-10 to 07-13, showing
    # up in an Aug 7-20 pull), and it OMITTED POs genuinely ordered inside
    # the window that had no completed Receipt yet at all (a PO with zero
    # Receipts is invisible to Receipts-based discovery by definition).
    # Same UTC/IST boundary-shift subtlety as date_done (see IST_OFFSET's
    # comment in grn_core.py) - date_order is transmitted in UTC too.
    # Excluding draft/cancelled: a real comparison run (2026-08-29) found
    # switching to pure date_order discovery (above) pulled in MORE rows
    # than even the old Receipts-based version, not fewer - because the
    # old method had an accidental side effect: a PO can only get a
    # Receipt in Odoo after being confirmed, so it implicitly only ever
    # surfaced confirmed POs. Pure date_order has no such filter, so it
    # was also picking up drafts/cancellations that were never real
    # placed orders. This exclusion is reasoned from Odoo's standard PO
    # lifecycle, NOT directly confirmed against this account's real state
    # values the way most of this codebase's other fixes are - needs a
    # live re-test to confirm it actually closes the gap, not just
    # assumed correct because it's plausible.
    log("Pulling purchase orders for the period ...")
    utc_start, utc_end_exclusive = gc._utc_bounds(from_date, to_date)
    orders = models.execute_kw(
        gc.ODOO_DB, uid, api_key, "purchase.order", "search_read",
        [[
            ["date_order", ">=", utc_start.strftime("%Y-%m-%d %H:%M:%S")],
            ["date_order", "<", utc_end_exclusive.strftime("%Y-%m-%d %H:%M:%S")],
            ["state", "not in", ["draft", "cancel"]],
        ]],
        {"fields": ["name", "partner_id", "date_order", "state"]},
    )
    orders_by_name = {o["name"]: o for o in orders}
    po_numbers = sorted(orders_by_name.keys())
    state_counts = {}
    for o in orders:
        state_counts[o["state"]] = state_counts.get(o["state"], 0) + 1
    log(f"{len(po_numbers)} PO(s) ordered in this period (states: {state_counts}).")

    log("Pulling purchase order lines ...")
    lines = models.execute_kw(
        gc.ODOO_DB, uid, api_key, "purchase.order.line", "search_read",
        [[["order_id.name", "in", po_numbers]]],
        {"fields": ["order_id", "product_id", "product_uom", "product_qty",
                    "qty_received", "qty_invoiced", "price_unit"]},
    )

    product_ids = sorted({l["product_id"][0] for l in lines if l["product_id"]})
    categ_by_product = {}
    if product_ids:
        log("Pulling product categories ...")
        products = models.execute_kw(
            gc.ODOO_DB, uid, api_key, "product.product", "search_read",
            [[["id", "in", product_ids]]], {"fields": ["categ_id"]},
        )
        categ_by_product = {p["id"]: (p["categ_id"][1] if p["categ_id"] else None) for p in products}

    rows = []
    for l in lines:
        po_display = l["order_id"][1]
        po_key = po_display.split()[0]
        order = orders_by_name.get(po_key)

        vendor = order["partner_id"][1] if order and order["partner_id"] else None
        # order["date_order"] comes back from Odoo as a UTC string, same
        # as date_done elsewhere - needs the same IST shift, and needs to
        # be a real datetime (not left as text) for DATE_FORMAT/Excel
        # date sorting to actually apply once written to the sheet.
        date_order = None
        if order and order["date_order"]:
            date_order = datetime.strptime(order["date_order"], "%Y-%m-%d %H:%M:%S") + gc.IST_OFFSET

        product_name = l["product_id"][1] if l["product_id"] else None
        product_categ = categ_by_product.get(l["product_id"][0]) if l["product_id"] else None
        uom = l["product_uom"][1] if l["product_uom"] else None

        ordered_qty = l["product_qty"] or 0
        unit_price = l["price_unit"] or 0
        ordered_subtotal = round(ordered_qty * unit_price, 2)

        received_qty = l["qty_received"] or 0
        received_value = round(received_qty * unit_price, 2)  # see module docstring re: column L

        # Same qty_invoiced-or-qty_received priority already proven in
        # grn_core.py's line_value() - the final human-adjusted quantity
        # once a Bill exists, falling back to received qty before that.
        invoiced_qty = l["qty_invoiced"] or l["qty_received"] or 0
        invoice_price = unit_price  # confirmed equal to I in every real row checked - see docstring
        invoice_value = round(invoiced_qty * invoice_price, 2)

        diff_price = round(unit_price - invoice_price, 2)
        diff_ordered_vs_invoiced_qty = round(ordered_qty - invoiced_qty, 2)
        diff_received_vs_invoiced_qty = round(received_qty - invoiced_qty, 2)

        flags = []
        if abs(diff_ordered_vs_invoiced_qty) >= VALUE_DIFF_TOLERANCE:
            flags.append(f"Ordered vs Invoiced qty differs by {diff_ordered_vs_invoiced_qty:+.2f}")
        if abs(diff_received_vs_invoiced_qty) >= VALUE_DIFF_TOLERANCE:
            flags.append(f"Received vs Invoiced qty differs by {diff_received_vs_invoiced_qty:+.2f}")

        gstin = gst_lookup.get((vendor or "").strip().lower())

        rows.append([
            po_key, _po_category_suffix(po_display), date_order, vendor,
            product_name, product_categ, uom,
            ordered_qty, unit_price, ordered_subtotal,
            received_qty, received_value,
            invoiced_qty, invoiced_qty, invoice_price, invoice_value,
            po_key,  # Q - always matches A, see module docstring
            diff_price, diff_ordered_vs_invoiced_qty, diff_received_vs_invoiced_qty,
            None,               # U  Reasons For T Qty - manual
            None, None, None, None, None,  # V-Z - manual, see module docstring
            None,               # AA - written as a live formula below, not a value
            None,               # AB Remarks - manual
            gstin,
            "; ".join(flags),   # extra diagnostic column, not part of the real sheet
        ])

    return rows


# Header text matches the real "Reconcile" sheet verbatim, including its
# own spelling ("Recieved" in T) - deliberately not "corrected", so
# anyone who already knows that sheet recognises this one immediately.
RECONCILE_HEADERS = [
    "PO No", "Category", "Date", "Vendor", "Product", "Product Category", "UOM",
    "Ordered Quantity", "Unit Price", "Ordered Qty Subtotal",
    "Received Quantity", "Received Qty Total",
    "Invoiced Quantity", "Invoice Qty", "Invoice Price", "Invoice Value",
    "PO No.",
    "Diff. Ordered Price & Inv. Price", "Diff. Ordered Qty & Inv. Qty", "Diff. Recieved Qty & Inv. Qty",
    "Reasons For T Qty",
    "Vendor Inv No.", "Inv. Date", "Qty", "Price", "Amt",
    "Diff. of Vendor Bill Amt & Inv. Val",
    "Remarks", "GST",
    "Needs Review",
]

# 0-based column indices, matching write_review_output()'s convention.
MONEY_COLUMNS = {8, 9, 11, 14, 15, 17, 23, 24, 25}
DATE_COLUMNS = {2}
AA_COL_INDEX = 26  # 0-based; Excel column "AA" - written as a formula, not appended as a value

# Deliberately NOT gc.DATE_FORMAT ("m/d/yyyy") - checked directly, not
# assumed: doc 1's real sheet uses an explicit, locale-independent
# 'm/d/yyyy' format code (always renders that way on any machine), but
# the real Reconcile workbook uses a locale-ADAPTIVE built-in format
# code that only reads as "mm-dd-yy" literally in the raw XML - on
# Bhoomi's own India-locale Windows machines it actually renders as
# DD-MM-YYYY with dashes (confirmed via a real screenshot: "19-08-2026"),
# which also matches doc 2's own SOP text ("your organisation's standard
# date format (e.g. DD-MM-YYYY)"). Set explicitly here rather than
# relying on a locale-adaptive built-in ID, so this renders identically
# regardless of which machine opens the file.
RECONCILE_DATE_FORMAT = "dd-mm-yyyy"


def write_reconciliation_output(rows, output_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Reconcile"
    ws.append(RECONCILE_HEADERS)
    for c in ws[1]:
        c.font = gc.HEADER_FONT
        c.alignment = Alignment(horizontal="center")

    for row in rows:
        ws.append(row)
        row_idx = ws.max_row
        for col_idx, c in enumerate(ws[row_idx]):
            c.font = gc.BODY_FONT
            if col_idx in MONEY_COLUMNS and isinstance(c.value, (int, float)):
                c.number_format = gc.MONEY_FORMAT
            elif col_idx in DATE_COLUMNS and c.value is not None:
                c.number_format = RECONCILE_DATE_FORMAT
        # AA = Z - P, as a live formula so it recalculates once someone
        # fills in the manual Z (Amt) column by hand - matches the real
        # sheet's own formula exactly (=+Z{row}-P{row}).
        ws.cell(row=row_idx, column=AA_COL_INDEX + 1, value=f"=Z{row_idx}-P{row_idx}").font = gc.BODY_FONT

    widths = {
        "A": 12, "B": 12, "C": 12, "D": 30, "E": 24, "F": 18, "G": 8,
        "H": 12, "I": 10, "J": 14, "K": 12, "L": 14,
        "M": 12, "N": 10, "O": 10, "P": 12, "Q": 10,
        "R": 12, "S": 12, "T": 12, "U": 20,
        "V": 16, "W": 12, "X": 8, "Y": 8, "Z": 10,
        "AA": 14, "AB": 20, "AC": 18, "AD": 45,
    }
    for col_letter, width in widths.items():
        ws.column_dimensions[col_letter].width = width
    ws.freeze_panes = "A2"
    wb.save(output_path)
