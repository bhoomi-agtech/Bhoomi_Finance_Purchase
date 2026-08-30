"""
Bhoomi GRN Tool - Verification tab.

Compares this tool's own automated output against a manually-prepared
reference file for the same tab, and writes a single flat report of
what matched cleanly, what matched but differs, what's in the manual
file but missing from ours, and what's in ours but not the manual file.
This is the same comparison done by hand throughout this project's
development (P58746, P60072, the Aug 7-20 Reconciliation PO-set
comparison, etc.) - now a button instead of a one-off script.

Column locations are found by header TEXT in both files, scanning the
first few rows for whichever one looks like a real header row - never a
fixed row/column position, since a manually-prepared reference file
may have an extra title row above its real header (the real Reconcile
workbook does exactly this), and its layout isn't guaranteed to match
ours exactly. Same "locate by name, not position" rule as every other
extractor in this project. Header matching is FUZZY, not exact-only
(see _match_column()) - a real manual file's headers are often close to
but not byte-identical to our own output's ("SKU Code" vs "SKU",
confirmed real case), and requiring an exact match rejected a file a
person would recognise immediately as the right one.

Five modes - one per automation tab, except Tab 4 (Purchase Import),
which gets two, since it produces two different files across its two
stages and a single mode was ambiguous about which one it checked
(confirmed real confusion: a user picked the Stage 1 Import file for a
mode that was actually built for Stage 2 only). Each mode has a fixed
KEY (columns that uniquely identify a row) and a list of columns to
compare for a value difference:

  pull_grn                 - key: Reference
  review_report             - key: Source Document (one row per PO)
  reconciliation             - key: PO No + Product (one row per PO line item)
  purchase_import_file       - key: PO No + Product Name (Tab 4 Stage 1 output)
  purchase_import_upload     - key: Bill Number + SKU (Tab 4 Stage 2 output)

Numeric columns are compared with the same +-1 tolerance used
throughout this project (VALUE_DIFF_TOLERANCE); text columns are
compared case-insensitively with whitespace trimmed, to avoid noise
from trivial formatting differences that aren't real discrepancies.
"""

import re
from dataclasses import dataclass, field

import openpyxl
from openpyxl.styles import Alignment, Font

import grn_core as gc

NUMERIC_TOLERANCE = gc.VALUE_DIFF_TOLERANCE


@dataclass
class ModeConfig:
    label: str
    key_columns: list
    compare_columns: list
    numeric_columns: set = field(default_factory=set)  # subset of compare_columns treated as numbers
    # Lowercased sheet-name hints, used ONLY to break a tie between
    # several equally-well-matching sheets in the SAME workbook - never
    # used to silently pick a winner when there's no tie, and never
    # overrides an unambiguous single best match. Left empty for modes
    # where no single name is reliably "the right one" (e.g. a workbook
    # with one tab per month - genuinely needs a human decision).
    preferred_sheet_names: list = field(default_factory=list)


MODES = {
    "pull_grn": ModeConfig(
        label="Pull GRN Data",
        key_columns=["Reference"],
        compare_columns=["Date of Transfer", "Source Document", "Contact"],
        numeric_columns=set(),
    ),
    "review_report": ModeConfig(
        label="GRN Review Report",
        key_columns=["Source Document"],
        compare_columns=["PO value", "GRN Value"],
        numeric_columns={"PO value", "GRN Value"},
    ),
    "reconciliation": ModeConfig(
        label="Purchase Reconciliation",
        key_columns=["PO No", "Product"],
        compare_columns=["Ordered Quantity", "Unit Price", "Received Quantity", "Invoiced Quantity", "Invoice Value"],
        numeric_columns={"Ordered Quantity", "Unit Price", "Received Quantity", "Invoiced Quantity", "Invoice Value"},
        # The real reference workbook ("Purchase Reconciliation
        # 19.08.26.xlsx") has "Reconcile", "Import", and "Odoo" sheets
        # that all legitimately share many of these same column headers
        # (Import is literally built by copying Reconcile's own columns,
        # per doc 3) - a real tie, not an accident, but "Reconcile" is
        # unambiguously the doc-2-relevant one.
        preferred_sheet_names=["reconcile"],
    ),
    # Tab 4 has TWO stages producing TWO different files, so it needs
    # TWO modes - a single "Purchase Import" mode was ambiguous about
    # which stage it checked (confirmed real confusion: a user picked
    # the Stage 1 Import file for what was actually a Stage-2-only mode,
    # since the file was literally named "Purchase Import ....xlsx").
    "purchase_import_file": ModeConfig(
        label="Purchase Import - Import File (Stage 1)",
        # "Product Name" (not the combined "Product" field) only exists
        # as its own column on the real workbook's "Import" sheet, not
        # "Reconcile" or "Odoo" - along with the preferred_sheet_names
        # hint below, this is what separates this mode's real target
        # sheet from Reconciliation's, even though both modes' wanted
        # headers otherwise overlap heavily (Import's columns A-R are
        # literally copied from Reconcile, per doc 3).
        key_columns=["PO No", "Product Name"],
        compare_columns=["Ordered Quantity", "Unit Price", "Invoiced Quantity", "Invoice Value"],
        numeric_columns={"Ordered Quantity", "Unit Price", "Invoiced Quantity", "Invoice Value"},
        preferred_sheet_names=["import"],
    ),
    "purchase_import_upload": ModeConfig(
        label="Purchase Import - Zoho Upload File (Stage 2)",
        # "Bill Number" holds the PO number in both our own output
        # (purchase_import_core.write_upload_output) and the real
        # workbook's own "Upload" sheet (confirmed earlier this session
        # - real rows there literally have PO numbers like "P66327" in
        # this column) - same key shape as Reconciliation's (PO, line
        # item) pair, just under Zoho's own column name for it.
        key_columns=["Bill Number", "SKU"],
        compare_columns=["Quantity", "Rate", "Value", "Adjustment"],
        numeric_columns={"Quantity", "Rate", "Value", "Adjustment"},
        # The real workbook's "Upload" sheet has distinctive headers
        # ("Bill Date", "Transaction Posting Date", "GST Treatment", "Is
        # Inclusive Tax") not shared with its other sheets, so a tie is
        # unlikely here - kept as a hint anyway for consistency with the
        # Reconciliation mode above, in case a future version of the
        # file adds an overlapping sheet.
        preferred_sheet_names=["upload", "zoho upload"],
    ),
}


class VerificationError(Exception):
    """Message safe to show a non-technical user."""


def _match_column(wanted_lower, row_map):
    """Resolves one wanted header (already lowercased) to a column index
    in row_map ({header text lowercased: column index}). A manually-
    prepared file's headers are often CLOSE to but not byte-identical to
    our own output's (confirmed real case: our "SKU Code" vs the real
    Import sheet's "SKU"; our "Vendor (Odoo)" vs its plain "Vendor") -
    an exact-only match would reject a file a person would recognise
    immediately as the right one.

    Prefers an exact match; falls back to a substring match (either
    direction) ONLY if EXACTLY ONE column qualifies. A wanted term that
    matches more than one real column (e.g. "quantity" against both
    "Ordered Quantity" and "Invoiced Quantity") is treated as no match
    at all, not a guess - silently picking one would risk comparing the
    wrong field without any error to show for it, which is worse than a
    loud failure. This is why compare_columns/key_columns in MODES are
    kept reasonably specific ("Ordered Quantity", not just "Quantity") -
    a vague wanted term is exactly what makes this fallback ambiguous."""
    if wanted_lower in row_map:
        return row_map[wanted_lower]
    candidates = {idx for text, idx in row_map.items() if wanted_lower in text or text in wanted_lower}
    return candidates.pop() if len(candidates) == 1 else None


def _find_header_row(ws, wanted_headers, max_scan_rows=5):
    """Scans the first max_scan_rows rows for whichever one resolves the
    most of `wanted_headers` via _match_column() - handles a reference
    file that has an extra title row above its real header, like the
    real Reconcile workbook does. Returns (header_row_index,
    {lowercased header text: column index})."""
    wanted_lower = [h.lower() for h in wanted_headers]
    best_row, best_map, best_score = None, {}, 0
    for r in range(1, max_scan_rows + 1):
        row_map = {}
        for c in range(1, ws.max_column + 1):
            v = ws.cell(row=r, column=c).value
            if v:
                row_map[str(v).strip().lower()] = c
        score = sum(1 for h in wanted_lower if _match_column(h, row_map) is not None)
        if score > best_score:
            best_row, best_map, best_score = r, row_map, score
    if best_row is None or best_score == 0:
        raise VerificationError(
            "Could not find a header row containing any of the expected "
            f"columns ({', '.join(wanted_headers)}) in the first "
            f"{max_scan_rows} rows. Is this the right file/sheet?"
        )
    return best_row, best_map


def _to_number(v):
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        cleaned = re.sub(r"[,₹$\s]", "", v.strip())
        if cleaned in ("", "-"):
            return None
        try:
            return float(cleaned)
        except ValueError:
            return None
    return None


def _values_differ(a, b, is_numeric):
    if is_numeric:
        na, nb = _to_number(a), _to_number(b)
        if na is None and nb is None:
            return False
        if na is None or nb is None:
            return True
        return abs(na - nb) > NUMERIC_TOLERANCE
    sa = "" if a is None else str(a).strip().lower()
    sb = "" if b is None else str(b).strip().lower()
    return sa != sb


def _find_best_sheet(wb, wanted_headers, preferred_sheet_names=None, max_scan_rows=5):
    """Scans EVERY sheet (not just the 'active' one) for whichever has a
    row matching the most `wanted_headers` - a multi-sheet reference
    workbook's active sheet is just whatever was selected when someone
    last saved it, not necessarily the one with the data we want (the
    real Reconcile workbook has 8 sheets; its own 'Reconcile' tab is not
    always the one Excel reopens to). Returns (worksheet, header_row,
    colmap) for the best match.

    If more than one sheet ties for the best score, `preferred_sheet_names`
    (lowercased) is used ONLY to break that tie, never to override an
    already-unambiguous best match. If the tie isn't resolved by that
    either (e.g. a workbook with a separate tab per month, all sharing
    the same headers - confirmed real case: "Daily GRN vs Invoice
    reconciliation.xlsx" has a "Jul 26", "July 24", etc.), this raises
    rather than silently picking one - silently guessing wrong here would
    produce a confidently-wrong report, not just a blank one."""
    candidates = []  # (score, ws, header_row, colmap)
    for name in wb.sheetnames:
        ws = wb[name]
        try:
            header_row, colmap = _find_header_row(ws, wanted_headers, max_scan_rows)
        except VerificationError:
            continue
        score = sum(1 for h in wanted_headers if _match_column(h.lower(), colmap) is not None)
        candidates.append((score, ws, header_row, colmap))

    if not candidates:
        raise VerificationError(
            "Could not find a header row containing any of the expected "
            f"columns ({', '.join(wanted_headers)}) in ANY sheet of this "
            "workbook. Is this the right file?"
        )
    best_score = max(c[0] for c in candidates)
    tied = [c for c in candidates if c[0] == best_score]

    if len(tied) > 1 and preferred_sheet_names:
        preferred = [c for c in tied if c[1].title.strip().lower() in preferred_sheet_names]
        if len(preferred) == 1:
            tied = preferred

    if len(tied) > 1:
        names = ", ".join(f"'{c[1].title}'" for c in tied)
        raise VerificationError(
            f"This workbook has more than one sheet that could be the right "
            f"one ({names}) - often means a separate tab per month. Rename "
            f"the sheet you want to use to something unique, or delete/hide "
            f"the others, then try again."
        )
    _, ws, header_row, colmap = tied[0]
    return ws, header_row, colmap


def _extract_rows(path, cfg, log=print):
    wb = openpyxl.load_workbook(path, data_only=True)
    wanted = cfg.key_columns + cfg.compare_columns
    ws, header_row, colmap = _find_best_sheet(wb, wanted, cfg.preferred_sheet_names)
    log(f"  Using sheet '{ws.title}', header row {header_row}.")

    missing_cols = [h for h in wanted if _match_column(h.lower(), colmap) is None]
    if missing_cols:
        log(f"  Warning: column(s) not found in {path} (sheet '{ws.title}'): {', '.join(missing_cols)} - treated as blank.")

    key_idx = {k: _match_column(k.lower(), colmap) for k in cfg.key_columns}
    compare_idx = {c: _match_column(c.lower(), colmap) for c in cfg.compare_columns}

    rows = {}
    dup_keys = 0
    for r in range(header_row + 1, ws.max_row + 1):
        key_parts = []
        ok = True
        for k in cfg.key_columns:
            idx = key_idx[k]
            v = ws.cell(row=r, column=idx).value if idx else None
            if v in (None, ""):
                ok = False
                break
            key_parts.append(str(v).strip())
        if not ok:
            continue
        key = tuple(key_parts)
        data = {}
        for c in cfg.compare_columns:
            idx = compare_idx[c]
            data[c] = ws.cell(row=r, column=idx).value if idx else None
        if key in rows:
            dup_keys += 1
            continue  # first occurrence wins - see module docstring on key uniqueness
        rows[key] = data

    if dup_keys:
        log(f"  Note: {dup_keys} row(s) in {path} had a duplicate key - only the first occurrence of each was used.")
    return rows


def verify(mode, our_path, manual_path, log=print):
    if mode not in MODES:
        raise VerificationError(f"Unknown verification mode: {mode}")
    cfg = MODES[mode]

    log(f"Reading our output: {our_path}")
    our_rows = _extract_rows(our_path, cfg, log=log)
    log(f"  {len(our_rows)} row(s).")

    log(f"Reading manual reference: {manual_path}")
    manual_rows = _extract_rows(manual_path, cfg, log=log)
    log(f"  {len(manual_rows)} row(s).")

    our_keys = set(our_rows.keys())
    manual_keys = set(manual_rows.keys())
    matched_keys = our_keys & manual_keys
    missing_keys = manual_keys - our_keys   # in manual, not in ours
    extra_keys = our_keys - manual_keys     # in ours, not in manual

    report_rows = []
    clean_count = 0
    diff_count = 0

    for key in sorted(matched_keys):
        our_data = our_rows[key]
        manual_data = manual_rows[key]
        diffs = [c for c in cfg.compare_columns if _values_differ(our_data.get(c), manual_data.get(c), c in cfg.numeric_columns)]
        status = "Different" if diffs else "Match"
        if diffs:
            diff_count += 1
        else:
            clean_count += 1
        row = list(key) + [status]
        for c in cfg.compare_columns:
            ov, mv = our_data.get(c), manual_data.get(c)
            row.append(ov)
            row.append(mv)
            if c in cfg.numeric_columns:
                no, nm = _to_number(ov), _to_number(mv)
                row.append(round(no - nm, 2) if (no is not None and nm is not None) else None)
            else:
                row.append(None)
        report_rows.append(row)

    for key in sorted(missing_keys):
        manual_data = manual_rows[key]
        row = list(key) + ["Missing from our output"]
        for c in cfg.compare_columns:
            row.append(None)
            row.append(manual_data.get(c))
            row.append(None)
        report_rows.append(row)

    for key in sorted(extra_keys):
        our_data = our_rows[key]
        row = list(key) + ["Extra in our output (not in manual file)"]
        for c in cfg.compare_columns:
            row.append(our_data.get(c))
            row.append(None)
            row.append(None)
        report_rows.append(row)

    summary = {
        "mode_label": cfg.label,
        "our_total": len(our_rows),
        "manual_total": len(manual_rows),
        "matched_clean": clean_count,
        "matched_different": diff_count,
        "missing": len(missing_keys),
        "extra": len(extra_keys),
    }
    return cfg, report_rows, summary


def _report_headers(cfg):
    headers = list(cfg.key_columns) + ["Status"]
    for c in cfg.compare_columns:
        headers.append(f"Automation: {c}")
        headers.append(f"Manual: {c}")
        if c in cfg.numeric_columns:
            headers.append(f"Diff: {c}")
        else:
            headers.append(f"(n/a): {c}")
    return headers


def write_verification_report(cfg, report_rows, summary, output_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Verification"

    title_font = Font(name="Calibri", size=12, bold=True)
    ws.append([f"Verification - {summary['mode_label']}"])
    ws["A1"].font = title_font
    ws.append([
        f"Our output: {summary['our_total']} row(s)  |  Manual file: {summary['manual_total']} row(s)  |  "
        f"Matched (clean): {summary['matched_clean']}  |  Matched (different): {summary['matched_different']}  |  "
        f"Missing from ours: {summary['missing']}  |  Extra in ours: {summary['extra']}"
    ])
    ws.append([])

    headers = _report_headers(cfg)
    ws.append(headers)
    # header_row_idx read AFTER appending, not before: ws.append([]) above
    # silently advances the write cursor without updating ws.max_row until
    # something with actual data is appended past it - computing this
    # index beforehand landed one row early and styled the wrong (blank)
    # row instead of the real header row. Confirmed via a real round-trip
    # read-back before shipping this, not assumed correct.
    header_row_idx = ws.max_row
    for c in ws[header_row_idx]:
        c.font = gc.HEADER_FONT
        c.alignment = Alignment(horizontal="center")

    # (n/a) placeholder columns for text fields are dropped before writing -
    # they only existed to keep row-building symmetric across numeric and
    # text compare_columns above.
    drop_cols = {i for i, h in enumerate(headers) if h.startswith("(n/a): ")}

    for row in report_rows:
        filtered = [v for i, v in enumerate(row) if i not in drop_cols]
        ws.append(filtered)
        row_idx = ws.max_row
        for c in ws[row_idx]:
            c.font = gc.BODY_FONT
            if isinstance(c.value, (int, float)):
                c.number_format = gc.MONEY_FORMAT

    filtered_headers = [h for i, h in enumerate(headers) if i not in drop_cols]
    for i, h in enumerate(filtered_headers, start=1):
        width = 14 if h == "Status" else max(12, min(28, len(h) + 2))
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = width

    ws.freeze_panes = f"A{header_row_idx + 1}"
    wb.save(output_path)
