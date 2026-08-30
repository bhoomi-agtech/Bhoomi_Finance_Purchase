"""
Bhoomi GRN Tool — shared core logic, used by the GUI (grn_tool_app.py).

Two things this module does, both read-only (search_count / search_read
only — never create/write/unlink, so nothing here can ever change data in
Odoo):

1. pull_grn() — live Odoo API replacement for doc 1's manual steps 2-4
   (Inventory > Receipts > filter Done + Date of Transfer > Export).
   Output matches the same 4-column shape already verified against every
   real GRN file used in the Purchase Converter Tool:
       Date of Transfer | Reference | Source Document | Contact

2. build_review_report() — automates doc 1 steps 6, 7, 9, 10, 11, 12 as a
   single report for a human to review before manually creating bills in
   Odoo. Step 8 (creating the actual bill) is deliberately NOT automated —
   see README.txt.

Every formula/filter here was verified against real data during
development, not assumed — see NOTES_technical.md for the full history
of what was checked and what was found wrong along the way (timezone
handling, Returns vs Receipts, PO display-name matching, qty_invoiced vs
qty_received priority, tax handling). This file is the cleaned-up,
production version of that work.
"""

import json
import os
import xmlrpc.client
from collections import defaultdict
from datetime import datetime, timedelta

import openpyxl
from openpyxl.styles import Alignment, Font

ODOO_URL = "https://erp.bhoomi.farm"
ODOO_DB = "bhoomi_erp"
ODOO_USERNAME = "srinivasan.tk@bhoomifarmers.com"

# Odoo's API always transmits Datetime fields (like date_done) in UTC, but
# this account is set to Asia/Calcutta, and the manual UI export
# displays/filters in that local timezone. A naive UTC-vs-UTC date
# boundary silently drops early-morning local receipts (e.g. 05:03 IST =
# 23:33 the PREVIOUS day in UTC). Every "local calendar day" boundary
# must be shifted by this amount before comparing against date_done.
IST_OFFSET = timedelta(hours=5, minutes=30)

BATCH_SIZE = 2000  # defensive pagination for wide date ranges
VALUE_DIFF_TOLERANCE = 1.0  # same tolerance convention as the Purchase Converter Tool

# Matches the real "Daily GRN vs Invoice reconciliation.xlsx" sheet's own
# look exactly (checked directly, not guessed): Calibri 11 bold headers
# with NO fill colour at all (just bold text, centered), Arial 11 plain
# body text, "#,##0.00" money format. That sheet was also checked for any
# highlighting on a row with a real ~1,100 mismatch (P59410) - none found
# anywhere in the first 500 rows scanned - so this tool no longer colours
# flagged rows either; "Needs Review" text is the only flag, matching
# their own convention instead of our own invented one.
#
# DATE_FORMAT was originally "m/d/yyyy" (doc 1's real reference sheet
# genuinely, deliberately uses that literal format - re-confirmed
# directly, not locale-adaptive - see NOTES_technical.md). Explicit user
# instruction (2026-08-29) overrides that per-document fidelity: every
# date column across every tab's output must align on one convention,
# DD-MM-YYYY, so a person comparing files from the same automation run
# doesn't see two different date orders. Changed to match
# reconciliation_core.RECONCILE_DATE_FORMAT exactly.
HEADER_FONT = Font(name="Calibri", size=11, bold=True)
BODY_FONT = Font(name="Arial", size=11)
DATE_FORMAT = "dd-mm-yyyy"
MONEY_FORMAT = "#,##0.00"


class OdooConnectionError(Exception):
    """Raised for anything connection/auth-related, with a message safe to
    show directly to a non-technical user (never includes the API key)."""


# The API key is stored in a small private settings file in the user's own
# Windows profile - NOT inside the shared "Purchase" project folder, so it
# can never get accidentally zipped up and emailed/shared along with the
# rest of the project. This is not encryption - it's the same practical
# secrecy level as a Windows environment variable would have had - but it
# sidesteps the real reliability problems a true env var caused during
# development (a newly-set variable isn't visible to already-running
# processes, including Explorer, until Explorer is restarted or the user
# signs out - not something to expect a non-technical user to work through).
# The app reads its own file on every startup instead, which just works.
CONFIG_DIR = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), "BhoomiGRNTool")
CONFIG_FILE = os.path.join(CONFIG_DIR, "config.json")


def _load_full_config():
    if not os.path.exists(CONFIG_FILE):
        return {}
    try:
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def save_api_key(key):
    # Merge, don't overwrite - CONFIG_FILE is shared with zoho_core.py's
    # Zoho credentials since Tab 3 was added. An earlier version of this
    # function did a blind overwrite here, which would silently delete
    # any saved Zoho connection the moment someone re-saved the Odoo key.
    os.makedirs(CONFIG_DIR, exist_ok=True)
    data = _load_full_config()
    data["odoo_api_key"] = key
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f)
    os.environ["ODOO_API_KEY"] = key  # usable immediately, no restart needed


def load_saved_api_key():
    if not os.path.exists(CONFIG_FILE):
        return None
    try:
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            return json.load(f).get("odoo_api_key")
    except Exception:
        return None


def has_saved_api_key():
    return bool(load_saved_api_key())


def clear_saved_api_key():
    # Same merge-safety as save_api_key() - remove only the Odoo key,
    # never delete the whole file (would also delete any saved Zoho
    # connection - see save_api_key()'s comment).
    data = _load_full_config()
    data.pop("odoo_api_key", None)
    os.makedirs(CONFIG_DIR, exist_ok=True)
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f)
    os.environ.pop("ODOO_API_KEY", None)


def get_api_key():
    """Prefers the saved settings file; falls back to a real environment
    variable if someone set one up directly (e.g. this dev machine)."""
    return load_saved_api_key() or os.environ.get("ODOO_API_KEY")


def connect():
    api_key = get_api_key()
    if not api_key:
        raise OdooConnectionError(
            "No Odoo API key has been set up yet.\n\n"
            "Go to the Setup tab, paste in the API key, and click Save."
        )
    common = xmlrpc.client.ServerProxy(f"{ODOO_URL}/xmlrpc/2/common")
    try:
        uid = common.authenticate(ODOO_DB, ODOO_USERNAME, api_key, {})
    except Exception as e:
        raise OdooConnectionError(f"Could not reach {ODOO_URL}:\n\n{e}")
    if not uid:
        raise OdooConnectionError(
            "Login to Odoo failed. The API key may have been deleted or "
            "expired - ask whoever manages the Odoo account to check."
        )
    models = xmlrpc.client.ServerProxy(f"{ODOO_URL}/xmlrpc/2/object")
    return uid, api_key, models


def test_connection():
    """Returns a short human-readable success message, or raises OdooConnectionError."""
    uid, api_key, models = connect()
    count = models.execute_kw(
        ODOO_DB, uid, api_key, "stock.picking", "search_count", [[["state", "=", "done"]]]
    )
    return f"Connected OK (user id {uid}). {count:,} completed transfers visible."


def _utc_bounds(from_date, to_date):
    local_start = datetime.strptime(from_date, "%Y-%m-%d")
    local_end_exclusive = datetime.strptime(to_date, "%Y-%m-%d") + timedelta(days=1)
    return local_start - IST_OFFSET, local_end_exclusive - IST_OFFSET


def _receipts_domain(from_date, to_date):
    utc_start, utc_end_exclusive = _utc_bounds(from_date, to_date)
    return [
        ("state", "=", "done"),
        ("picking_type_id.code", "=", "incoming"),
        # 'incoming' also covers customer/sales RETURNS coming back into
        # the warehouse (WH/RET/... references, origin "Return of
        # WH/OUT/...") - not a purchase receipt, must be excluded.
        ("origin", "not like", "Return of%"),
        ("date_done", ">=", utc_start.strftime("%Y-%m-%d %H:%M:%S")),
        ("date_done", "<", utc_end_exclusive.strftime("%Y-%m-%d %H:%M:%S")),
    ]


# ---------------------------------------------------------------------------
# 1. Pull GRN data (doc 1 steps 2-4)
# ---------------------------------------------------------------------------

def pull_grn(from_date, to_date, log=print):
    uid, api_key, models = connect()
    domain = _receipts_domain(from_date, to_date)

    total = models.execute_kw(ODOO_DB, uid, api_key, "stock.picking", "search_count", [domain])
    log(f"{total} Receipt(s) found for {from_date} to {to_date} (local time).")

    rows = []
    offset = 0
    while offset < total:
        batch = models.execute_kw(
            ODOO_DB, uid, api_key, "stock.picking", "search_read",
            [domain],
            {"fields": ["date_done", "name", "origin", "partner_id"],
             "offset": offset, "limit": BATCH_SIZE, "order": "date_done asc"},
        )
        for r in batch:
            contact = r["partner_id"][1] if r["partner_id"] else None
            utc_dt = datetime.strptime(r["date_done"], "%Y-%m-%d %H:%M:%S")
            local_dt = utc_dt + IST_OFFSET
            rows.append([local_dt, r["name"], r["origin"] or None, contact])
        offset += BATCH_SIZE
        log(f"  fetched {min(offset, total)} / {total}")

    return rows


def write_grn_output(rows, output_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(["Date of Transfer", "Reference", "Source Document", "Contact"])
    for c in ws[1]:
        c.font = HEADER_FONT
        c.alignment = Alignment(horizontal="center")
    for row in rows:
        ws.append(row)
        row_idx = ws.max_row
        ws.cell(row=row_idx, column=1).number_format = DATE_FORMAT
        for c in ws[row_idx]:
            c.font = BODY_FONT
    for col_letter, width in {"A": 14, "B": 16, "C": 14, "D": 40}.items():
        ws.column_dimensions[col_letter].width = width
    ws.freeze_panes = "A2"
    wb.save(output_path)


# ---------------------------------------------------------------------------
# 2. GRN Review Report (doc 1 steps 6, 7, 9, 10, 11, 12)
# ---------------------------------------------------------------------------

def build_review_report(from_date, to_date, log=print):
    uid, api_key, models = connect()

    log("Pulling Receipts for the period ...")
    domain = _receipts_domain(from_date, to_date)
    pickings = models.execute_kw(
        ODOO_DB, uid, api_key, "stock.picking", "search_read",
        [domain], {"fields": ["name", "origin", "state", "date_done"]},
    )
    by_po_pickings = defaultdict(list)
    for p in pickings:
        if p["origin"] and p["origin"].startswith("P"):
            by_po_pickings[p["origin"]].append(p)
    po_numbers = sorted(by_po_pickings.keys())
    log(f"{len(po_numbers)} distinct PO(s) with a Receipt in this period.")

    log("Checking for any cancelled receipts against these POs ...")
    cancelled = models.execute_kw(
        ODOO_DB, uid, api_key, "stock.picking", "search_read",
        [[["origin", "in", po_numbers], ["state", "=", "cancel"]]],
        {"fields": ["origin"]},
    )
    cancelled_pos = set(c["origin"] for c in cancelled)

    log("Pulling purchase order + line data ...")
    orders = models.execute_kw(
        ODOO_DB, uid, api_key, "purchase.order", "search_read",
        [[["name", "in", po_numbers]]],
        {"fields": ["name", "partner_id", "amount_total", "invoice_status", "invoice_ids"]},
    )
    orders_by_name = {o["name"]: o for o in orders}

    # Real Bill totals, ground truth not our own estimate, for any PO that
    # already has one (even a draft). Used to OVERRIDE our own "GRN Value"
    # estimate whenever a real Bill exists - found via P60072: the Bill's
    # line price (220) had been corrected directly on the Bill, never
    # propagated back to purchase.order.line's own price_unit (still 200)
    # - so our qty*price_unit-based estimate silently missed a real
    # post-creation correction that only exists on the Bill itself.
    # (Invoice value / Vendor Bill Creation / payment tracking were all
    # confirmed by Yamuna - 2026-08-29 call - to be a separate, later
    # process, not part of doc 1 at all, so this no longer computes or
    # displays those - just uses the Bill total for GRN Value accuracy.)
    all_invoice_ids = [iid for o in orders for iid in o["invoice_ids"]]
    invoice_total_by_id = {}
    if all_invoice_ids:
        invoices = models.execute_kw(
            ODOO_DB, uid, api_key, "account.move", "search_read",
            [[["id", "in", all_invoice_ids]]],
            {"fields": ["amount_total"]},
        )
        invoice_total_by_id = {i["id"]: i["amount_total"] for i in invoices}

    lines = models.execute_kw(
        ODOO_DB, uid, api_key, "purchase.order.line", "search_read",
        [[["order_id.name", "in", po_numbers]]],
        {"fields": ["order_id", "product_id", "product_qty", "qty_received", "qty_invoiced",
                    "price_unit", "price_subtotal", "price_total"]},
    )
    lines_by_po = defaultdict(list)
    for l in lines:
        # order_id[1] is Odoo's DISPLAY name (e.g. "P61057 (FOBO)"), not
        # the clean "name" the rest of this function keys on.
        po_key = l["order_id"][1].split()[0]
        lines_by_po[po_key].append(l)

    def line_value(l):
        # Prefer qty_invoiced (the final, human-adjusted quantity once a
        # bill exists); fall back to qty_received only when nothing has
        # been invoiced yet. price_unit alone is untaxed - price_total /
        # price_subtotal gives the real per-line tax multiplier without
        # this code needing to know or look up any GST rate itself.
        qty = l["qty_invoiced"] or l["qty_received"] or 0
        subtotal = l["price_subtotal"] or 0
        total = l["price_total"] or 0
        tax_multiplier = (total / subtotal) if subtotal else 1.0
        return qty * (l["price_unit"] or 0) * tax_multiplier

    report_rows = []
    for po in po_numbers:
        order = orders_by_name.get(po)
        po_lines = lines_by_po.get(po, [])
        pos_pickings = by_po_pickings[po]

        vendor = order["partner_id"][1] if order and order["partner_id"] else None
        po_value = order["amount_total"] if order else None
        invoice_status = order["invoice_status"] if order else None
        real_bill_total = None
        if order and order["invoice_ids"]:
            total_amounts = [invoice_total_by_id[i] for i in order["invoice_ids"] if i in invoice_total_by_id]
            if total_amounts:
                real_bill_total = round(sum(total_amounts), 2)

        estimated_bill_value = round(sum(line_value(l) for l in po_lines), 2)
        # Prefer the real Bill's own total whenever one exists - it's
        # authoritative ground truth, not an estimate, and can reflect a
        # post-creation correction (price or quantity) made directly on the
        # Bill that purchase.order.line never sees. Only fall back to our
        # own qty*price_unit estimate when nothing has been billed yet.
        computed_bill_value = real_bill_total if real_bill_total is not None else estimated_bill_value
        value_diff = round(computed_bill_value - po_value, 2) if po_value is not None else None

        flagged = []
        if order is None:
            flagged.append("PO not found in Purchase Orders - check manually")
        if po in cancelled_pos:
            flagged.append("Has a cancelled receipt too - verify which one is correct")
        if value_diff is not None and abs(value_diff) >= VALUE_DIFF_TOLERANCE:
            flagged.append(f"Bill value differs from PO value by {value_diff:+.2f}")
        if invoice_status == "invoiced":
            flagged.append("Already invoiced in Odoo - this may be historical, not pending")

        latest_transfer = max((p["date_done"] for p in pos_pickings), default=None)
        references = "; ".join(p["name"] for p in pos_pickings)

        report_rows.append([
            latest_transfer, references, po, vendor,
            None,  # Category - not yet grounded, see NOTES_technical.md
            po_value, computed_bill_value,
            len(pos_pickings), po in cancelled_pos, invoice_status, value_diff,
            "; ".join(flagged),
        ])

    return report_rows


# Columns A-G match the finance team's own "Daily GRN vs Invoice
# reconciliation.xlsx" sheet exactly - same names, same order, for the
# part of it that's actually doc 1's own workflow. Invoice value, Vendor
# Bill Creation, and payment tracking were confirmed by Yamuna (call,
# 2026-08-29) to be a separate, later process - not part of doc 1 - so
# they're dropped entirely rather than left as blank placeholders.
# Category is still genuinely unconfirmed (left blank, not guessed).
# Columns after G are this tool's own diagnostics, not part of the
# sheet's own format.
REVIEW_HEADERS = [
    "Date of Transfer", "Reference", "Source Document", "Contact", "Category",
    "PO value", "GRN Value",
    "Receipt Count", "Has Cancelled Receipt", "Invoice Status (Odoo)", "Difference (GRN - PO)",
    "Needs Review",
]
MONEY_COLUMNS = {5, 6, 10}  # PO value, GRN Value, Difference (GRN - PO)
DATE_COLUMNS = {0}  # Date of Transfer


def write_review_output(rows, output_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "GRN Review Report"
    ws.append(REVIEW_HEADERS)
    for c in ws[1]:
        c.font = HEADER_FONT
        c.alignment = Alignment(horizontal="center")
    for row in rows:
        ws.append(row)
        row_idx = ws.max_row
        for col_idx, c in enumerate(ws[row_idx]):
            c.font = BODY_FONT
            if col_idx in MONEY_COLUMNS and isinstance(c.value, (int, float)):
                c.number_format = MONEY_FORMAT
            elif col_idx in DATE_COLUMNS and c.value is not None:
                c.number_format = DATE_FORMAT
    widths = {"A": 14, "B": 16, "C": 14, "D": 40, "E": 14, "F": 14, "G": 14,
              "H": 12, "I": 14, "J": 16, "K": 14, "L": 55}
    for col_letter, width in widths.items():
        ws.column_dimensions[col_letter].width = width
    ws.freeze_panes = "A2"
    wb.save(output_path)
