# Bhoomi Purchase Automation Tool — technical notes

Renamed from "Bhoomi GRN Tool" (2026-08-29, see the dated entry below)
once its scope grew past doc 1 alone to cover doc 2 and cross-report
verification too - the internal module/file names (`grn_core.py`,
`GRN 2026-...xlsx`, `%APPDATA%\BhoomiGRNTool\`) were deliberately left
as-is rather than renamed throughout, since renaming the APPDATA config
folder specifically would have broken the Odoo/Zoho connections already
set up on this machine. Earlier dated entries below still say "Bhoomi
GRN Tool" where that was the app's actual name at the time - left as an
accurate historical record, not updated retroactively.

Live Odoo API tool covering doc 1's steps 2-4 (Receipts export) and 6, 7,
9, 10, 11, 12 (a review report). Deliberately stops there — see
`README.txt` and the module docstring in `grn_core.py` for the full
scope boundary (read-only everywhere; step 8, bill creation, and step 5,
the Google Sheet update, are both out of scope by design, not an
oversight).

## 2026-08-30 (latest) — Zoho Upload adjustment logic was fundamentally wrong; GRN date format unified to DD-MM-YYYY

User reviewed a real Tab 4 run (`Purchase Import 2026-08-18 to 2026-08-19.xlsx` /
`Zoho Upload.xlsx`) and flagged two problems directly: dates weren't
aligned to DD-MM-YYYY everywhere, and "the Zoho upload sheet, our
adjustment is all wrong" - with a precise clue: "Rounding off does not
happen at Quantity or at Rate cols it happens at the value which is
calculated as quantity * Rate," and a pointer to check the real
`Purchase Reconciliation 19.08.26.xlsx` Upload tab directly.

**Investigation, grounded against that real file (not assumed):**
inspected the Upload sheet's real cell values AND formulas
(`data_only=True`/`False`) together. Found:
  - `Value` column is a live formula `=+L{row}*M{row}` (Quantity x
    Rate) - not a separately-rounded number.
  - Real `Quantity` values are frequently decimal (e.g. 632.4,
    218.5, 71.1) - directly contradicting the prior implementation's
    assumption that the output `Quantity` column should hold a
    rounded whole number.
  - `Adjustment` column is `=+VLOOKUP(C{row},Adj!D:G,4,)` - looked up
    from a pivot table on the `Adj` sheet. That pivot's own columns
    are: D = PO/Bill Number, E = "Sum of Value" (SUM of the Upload
    sheet's Value column, per PO, across ALL that PO's lines), F =
    `ROUND` of that PO total, G = F - E (the adjustment). Confirmed
    against ~10 real non-zero rows (P66308, P66286, P66262, P66260,
    P66255, P66293, P66227, P66223, plus P64426/P66019 checked
    earlier) - every one matches `round_half_up(sum of true qty*rate
    for the PO) - (sum of true qty*rate for the PO)` exactly.
  - For a multi-line PO (e.g. P66286 = 2 lines), checked the actual
    formulas: the first line's Adjustment cell is a literal `0`, only
    the LAST line has the live VLOOKUP formula. This is a manual
    convention baked into the real file, not a coincidence - the
    adjustment belongs on the PO's last line, not its first.

**What was wrong before:** `build_upload_rows()` rounded each line's
Quantity individually (`_round_half_up(qty)`), multiplied by price to
get a "rounded value," summed those per PO, and compared the sum
against `invoice_value` (a field from doc 2's Invoice Value column,
sourced independently of Quantity x Rate - not guaranteed equal once a
conversion factor is involved). It also wrote the ROUNDED quantity into
the output's Quantity column, and put the adjustment on each PO's
FIRST line. All three were wrong: Quantity/Rate must stay unrounded in
the output, the true PO total must be `sum(qty * price)` computed
directly (not sourced from Invoice Value), and the adjustment goes on
the LAST line of the PO, not the first.

**Fix**, in `purchase_import_core.py`'s `build_upload_rows()`: compute
`po_true_totals[po] = sum(qty * price for each line)` directly (true,
unrounded values); `adjustment_by_po[po] = round(round_half_up(total) -
total, 2)`; count lines per PO up front and assign the adjustment only
when a line is the last occurrence of its PO, zero everywhere else;
write `l["qty"]` (unrounded) into the output's Quantity column instead
of `_round_half_up(l["qty"])`. The now-unused `invoice_value` field was
dropped from the per-line dict and from the Import-file's `required`
column check (was never actually needed to validate the file shape).

Verified directly against the real numbers before considering this
done: simulated the new logic against 6 real POs pulled from
`Purchase Reconciliation 19.08.26.xlsx` (P66308, P66286, P66262,
P66260, P66223, P66227) - every computed adjustment matched the real
Adj sheet's value exactly (0.5, 0.4, 0.2, 0.3, -0.2, -0.4).

**Second fix, same session:** `grn_core.py`'s `DATE_FORMAT` was
`"m/d/yyyy"` - deliberately, grounded against doc 1's own real
reference sheet at the time (see the 2026-08-29 "Tab 3's Date column"
entry below for why that was the considered-correct call then: two
different real source documents, two different real conventions, not
a single answer to unify). Direct, explicit user instruction now
overrides that per-document fidelity: "the dates in every place has to
be aligned DD-MM-YYYY" - read as a request for one consistent
convention across every tab's output, not a per-source-document match.
Changed `DATE_FORMAT` to `"dd-mm-yyyy"`, matching
`reconciliation_core.RECONCILE_DATE_FORMAT` exactly. Confirmed this is
purely a display format on real `datetime` cell values (not a
text/string change) by checking `verification_core.py` - it never
compares formatted date strings, so Tab 5 verification is unaffected.

Rebuilt. Windows Defender real-time protection is on with current
signatures and raised nothing on the freshly-written exe (no
`MpCmdRun`-triggered manual scan available on this session, but
on-access scanning covers the same ground). Smoke-tested: launched, ran
`build_upload_rows()` against the real Import file from the
2026-08-18/19 run - 395 lines, 62 non-zero adjustments, quantities
unrounded, adjustment on each PO's last line, matching every real case
checked above - and the exe opens and stays running without crashing.

**Same-day follow-up**: user reviewed a screenshot of the real Upload
sheet directly and pointed out a Value column (Quantity x Rate) sits
between Rate and Adjustment there - which this tool's own
`UPLOAD_HEADERS` didn't have, on the theory that Zoho auto-computes
Value on import so it wasn't needed in the file. Real point, missed:
the column isn't there for Zoho, it's there for a PERSON reviewing the
file before upload to see Quantity x Rate without doing the
multiplication by hand - same as the real reference file. Added
`"Value"` to `UPLOAD_HEADERS` (between Rate and Adjustment, matching
the real column order) and to `UPLOAD_MONEY_COLUMNS`; `build_upload_rows()`
now computes and writes it per line.

While adding it, caught a related precision bug: `Rate` was being
written as `round(l["price"], 2)` - a real value change, not just
display - which meant a row's own printed Value could disagree with
its own printed Quantity x Rate. Confirmed against the real file that
Rate is stored at FULL precision there too (a real 33.333... rate only
*displays* as "33.33" via cell formatting) and Value is computed from
that same full-precision Rate, not a rounded one. Fixed by writing
`l["price"]` unrounded and letting `MONEY_FORMAT` handle the 2-decimal
display, matching the real file and keeping this row's own Value
column exactly equal to its own Quantity x Rate. Also added `"Value"`
to `verification_core.py`'s `purchase_import_upload` mode
`compare_columns`/`numeric_columns`, since it's now a real output
column worth checking against a manual reference the same way Quantity/
Rate/Adjustment already are.

Verified: re-ran `build_upload_rows()` against the same real Import
file - `Value == Quantity * Rate` exactly (checked programmatically,
zero mismatches across all 395 rows), and the printed sample rows read
correctly (e.g. 23.2 x 15 = 348.0).

## 2026-08-30 (later still) — Odoo and Zoho credentials split into two separate files

Direct follow-up to the "SETTING UP A NEW COMPUTER" doc fix just below
this entry (which was itself already slightly wrong the moment it was
written - see there). User clarified the REAL intended operational
model: Odoo is per-person - every finance team member requests their
own API key and enters it themselves via the Setup tab, nothing to copy
between computers at all. Zoho is the opposite - the OAuth setup is too
complex for anyone but the admin, so it's done once and that ONE file
gets copied to every other computer as-is, with nobody there doing
anything.

**That model directly conflicts with the single shared `config.json`
this codebase had used since Zoho was first added.** If Odoo and Zoho
credentials live in the same file, copying that file to set up Zoho on
a new computer would silently overwrite whatever Odoo key that person
had already entered for themselves - exactly backwards from "Odoo is
individual, Zoho is copied." Not a hypothetical: this would have bitten
the very first real rollout to the finance team.

**Fix**: `zoho_core.py`'s `CONFIG_FILE` now points to its own dedicated
`%APPDATA%\BhoomiGRNTool\zoho_config.json`, separate from
`grn_core.py`'s `config.json` (which now holds only `odoo_api_key`,
unchanged otherwise). No other code needed to change - every actual
read/write already went through `zoho_core.py`'s own functions
(`load_credentials()`, `connect_and_save()`, etc.), so moving the one
`CONFIG_FILE` constant was the entire fix; `grn_tool_app.py` and
`zoho_get_refresh_token.py` both needed zero changes, the latter
because its own "copy this file" message already referenced
`zc.CONFIG_FILE` dynamically rather than a hardcoded path.

**Migrated this machine's already-working Zoho connection** rather than
requiring the whole OAuth dance to be redone: read the old shared
`config.json`, moved its `zoho_*`/`zoho_org_name` keys into the new
`zoho_config.json`, and stripped them back out of the old file (leaving
it Odoo-only, matching what a fresh install would look like now).
Verified directly after migrating, not assumed: `zc.has_saved_credentials()`
still returns the real connected org name, and `gc.has_saved_api_key()`
is unaffected - both credentials intact, split cleanly, nothing
re-entered by hand.

Rebuilt, re-scanned clean, smoke-tested.

## 2026-08-30 (later, doc-only) — new-computer setup was under-documented for Odoo specifically

User asked directly whether Odoo setup, Zoho setup, and the config-file
copy shortcut were all actually documented. Checked rather than assumed
- Odoo and Zoho each had their own setup section, but the
"copy config.json to set up a new computer" shortcut only appeared
inside the Zoho section, even though the same file holds the Odoo key
too (verified directly: `%APPDATA%\BhoomiGRNTool\config.json` currently
has `odoo_api_key` + all `zoho_*` keys together). Someone reading only
the Odoo "GETTING AN API KEY" section to set up a new machine would
never have learned they could skip that entirely by copying one file.

Fixed: added a new "SETTING UP A NEW COMPUTER" section to `README.txt`,
placed right after the Odoo setup steps, stating plainly that one file
carries both credentials and pointing to it - the Zoho section's own
mention was trimmed to point back to this new section instead of
duplicating it (avoids the two drifting out of sync later).

No code changed - README.txt only.

## 2026-08-30 (even later still) — Verification split into two Purchase Import modes; header matching made fuzzy

User hit `"Could not find a header row containing any of the expected
columns (Bill Number, SKU, Quantity, Rate, Adjustment) in ANY sheet"`
running Verification against a real, valid file. Root cause wasn't a
missing feature or a broken file - it was an ambiguous mode. Tab 4 has
two stages producing two different files (Import, then Zoho Upload),
but Verification only ever had one "Purchase Import" mode, built around
Stage 2's Upload-shaped columns. The user picked Stage 1's output
(`"Purchase Import 2026-08-08 to 2026-08-20.xlsx"`) because its
filename matched the mode's label - a completely reasonable choice that
happened to be the wrong stage for what that mode actually checked.
User's own diagnosis initially read this backwards (concluded
"verification stops at Import, doesn't cover Zoho Upload") because the
mislabeling pointed the wrong way - the real gap was the opposite: no
mode existed for the Import-stage file at all.

**Fix 1 - split the mode**: `"purchase_import"` -> two modes,
`"purchase_import_file"` (Stage 1, key `PO No + Product Name`, checked
against the real workbook's own `Import` sheet - `preferred_sheet_names
=["import"]` needed for the same Reconcile/Import/Odoo header-overlap
tie already documented for the `reconciliation` mode, since Import's
own columns are literally copied from Reconcile) and
`"purchase_import_upload"` (Stage 2, unchanged from the original
`"purchase_import"` mode, just renamed for clarity). GUI dropdown
labels now say "(Stage 1)" / "(Stage 2)" explicitly. Tested against the
user's own real Stage 1 file before shipping: 119 of 136 real rows
matched cleanly, 0 with a difference, 17 missing - sensible, and a
useful real result, not just "doesn't crash."

**Fix 2 - the bigger ask**: user's explicit framing - *"The verification
process must be able to parse thru any kind of manually uploaded sheet
... look intelligently for the column headers, might not be exactly
same as the automated process, but it will be close."* Header matching
in `_find_header_row()`/`_find_best_sheet()`/`_extract_rows()` was
exact-string-only before this. Added `_match_column()`: prefers an
exact match, falls back to a substring match (either direction) ONLY
when exactly one real column qualifies - a wanted term matching more
than one real column (e.g. "quantity" against both "Ordered Quantity"
and "Invoiced Quantity") resolves to no match at all, not a guess,
since silently picking the wrong one would produce a wrong comparison
with no error to show for it - worse than the loud failure it replaces.
This is also why every mode's `key_columns`/`compare_columns` stay
reasonably specific ("Ordered Quantity", never bare "Quantity") - a
vague wanted term is exactly what makes the fallback ambiguous.
Regression-tested `reconciliation` and `purchase_import_upload` against
the same real files after this change to confirm fuzzy matching didn't
change their already-correct sheet selection or row counts - both
came back identical to their pre-fuzzy-matching results.

Rebuilt, re-scanned clean, smoke-tested.

## 2026-08-30 (later still) — Setup tab made scrollable; the Output Folder Browse button was unreachable

User screenshotted the Setup tab right after the Output Folder section
above was added and reported not being able to enter a path - the
Entry there is deliberately `state="readonly"` (matching every other
file-picker Entry in this app - Browse is the only way in, typing isn't
supported anywhere), so what actually happened is worse: the section's
own "Browse..." button had been pushed below the visible window by
everything stacked above it (Odoo section + Zoho section + Output
Folder section), with no way to reach it short of manually resizing the
window - something not to expect of this audience. `SetupTab` was a
plain `tk.Frame` with no scrolling at all, so anything added past the
fixed `820x680` window height just silently became unreachable - this
is the SECOND section added to this tab in the same session (Zoho, then
Output Folder), and it already ran out of room.

**Fix**: `SetupTab.__init__` now wraps its content in a scrollable
`Canvas` + `Scrollbar` (a real inner `tk.Frame`, `self.inner`, holds
everything `build_ui()` builds - every widget-parent reference in that
method changed from `self` to `self.inner`), with mouse-wheel scrolling
bound only while the pointer is actually over this tab's canvas
(`bind_all` on `<Enter>`, `unbind_all` on `<Leave>` - binding
mouse-wheel globally without this would make this tab's scroll wheel
hijack every OTHER tab too, a real bug that would've been easy to ship
by just using `bind_all` unconditionally). This is a durable fix, not a
guess at a taller fixed size that could just as easily run out again
the next time something gets added to this tab.

Verified no widget-parent `self` reference was missed via a direct grep
across the whole class (`tk\.(Label|Frame|LabelFrame|Button|Entry|
Checkbutton)\(self[,)]`) before rebuilding - zero matches, confirming
every widget in this tab is now parented to `self.inner`, not the outer
`self`. Rebuilt, re-scanned clean, smoke-tested (stays running, no
crash) - actual scroll behaviour not visually confirmed by us, same "no
way to screenshot a native window from this session" limitation as
every other visual change this session; the user still needs to
confirm the Browse button is reachable now.

## 2026-08-30 (even later) — configurable output folder with per-run subfolders; Verification labels renamed

Two requests, same message.

**Verification labels**: "Our output file" -> "Automation Output file",
"Manually-prepared reference file" -> "Manual Output file" - the
`LabelFrame` text in `VerificationTab.build_ui()`, the result-summary
text in `on_worker_done()`, and (for full consistency, not explicitly
asked but a one-line change) the actual report file's own column
headers in `verification_core._report_headers()` ("Ours:" ->
"Automation:").

**Configurable output folder**: every tab previously wrote its output
file straight into `app_dir()` (next to the exe) with no way to change
that. Added:
- `get_output_base_dir(settings)` / `make_run_output_dir(settings,
  date_label)` in `grn_tool_app.py` - the base folder is a setting
  (`output_base_dir` in `grn_tool_settings.json`, defaulting to
  `app_dir()` if never set - fully backward compatible with every
  output path that existed before this), and each call creates (if
  needed) and returns `<base>/Automation_Outputs_Run_<date_label>`.
  Re-running the same date range reuses the same folder and overwrites
  its own prior file, same behaviour as before this folder structure
  existed - just now organized instead of loose files in the app
  directory.
- A "Output Folder" section added to `SetupTab` - Browse button (folder
  picker, not a file picker) + "Reset to default". `SetupTab` didn't
  previously take `settings` at all (only needed the separate
  `%APPDATA%\BhoomiGRNTool\config.json` for credentials) - added it as
  a constructor parameter, threaded through from `main()`.
- Every output-producing tab's path construction switched from
  `os.path.join(app_dir(), ...)` to
  `os.path.join(make_run_output_dir(self.settings, date_label), ...)`.
  `date_label` is the date range (`"{from}_to_{to}"`) for every tab
  that has one (Pull GRN Data, GRN Review Report, Purchase
  Reconciliation, Purchase Import Stage 1). Two deliberate exceptions,
  not treated the same way:
  - **Purchase Import Stage 2** has no date range of its own (it just
    reads back an existing Import file) - writes `Zoho Upload.xlsx`
    into `os.path.dirname(import_path)` instead, i.e. right next to
    whatever Import file it was built from, regardless of which folder
    that came from. Keeping Upload paired with its own Import file was
    judged more useful than inventing an unrelated date label for it.
  - **Verification** also has no date range (just compares two existing
    files) - uses today's date (`datetime.now().strftime("%Y-%m-%d")`)
    as the folder label instead.

Verified locally before rebuilding, not just re-reading the code:
confirmed the default-base-dir case creates the expected folder next to
the script, confirmed a custom base dir (via a temp directory) creates
the folder there instead, and confirmed calling
`make_run_output_dir()` twice with the same label returns the same
path and doesn't error on an already-existing folder (`os.makedirs(...,
exist_ok=True)`). Rebuilt, re-scanned clean, smoke-tested.

## 2026-08-30 (still later) — Verification tab gained a 4th mode: Purchase Import

User ran Stage 2 for real, got a `Zoho Upload.xlsx`, and asked what to
check it against - closing the gap flagged when Tab 4 first shipped
("Tab 4's own output isn't a supported mode here yet").

**Before adding the mode, checked the real output for something that
looked alarming**: 857 of 5,830 rows had `Quantity=0`. Investigated
before assuming either "bug" or "fine" - plotted the zero-quantity
rows' own dates and found them spread across the ENTIRE Aug 1-30 range
(only 109 of 857 in the most recent 3 days), which rules out "just not
invoiced yet" as the sole explanation. Traced it instead to
`build_upload_rows()` correctly carrying forward whatever `Invoiced
Quantity` the underlying Reconciliation data already had - a PO can
have multiple lines invoiced on different schedules, so some lines
legitimately showing 0 isn't new or wrong, just inherited. Recommended
the user spot-check one real example directly in Odoo rather than
taking this conclusion on faith, same as every other "probably fine"
finding in this project.

Added `"purchase_import"` to `verification_core.MODES`: key
`("Bill Number", "SKU")` (Bill Number holds the PO number in both our
own output and the real workbook's "Upload" sheet - confirmed earlier
this session), compare columns `Quantity`/`Rate`/`Adjustment`. Tested
against the real files before shipping: sheet auto-detection correctly
found the "Upload" sheet, and even with a real date-range mismatch
(our test file covered Aug 1-30, the reference only Aug 7-20ish) 119 of
136 real rows still matched by key (67 clean, 52 with a real value
difference) - a genuinely useful result despite the mismatch, which is
what prompted adding an explicit note to `README.txt`: run the
automation for a date range that actually overlaps the reference file,
or most rows will show as "extra" for a boring reason (they don't exist
yet in the older file) rather than a real problem.

Also fixed two remaining "checks Tabs 1-3" overclaims (`README.txt`,
`grn_tool_app.py`'s module docstring) back to "Tabs 1-4", now that it's
actually true again.

Rebuilt, re-scanned clean, smoke-tested.

## 2026-08-30 (yet later) — Yamuna's real correction: the conversion formula itself was wrong, not just the file shape

Yamuna clarified via email (relayed by the user): items like Sambar
Mix, Green Moong Sprouts, Brown Channa Sprouts, Horse Gram Sprouts
don't need converting - they're registered-vendor (NGV Naturals
Private Limited) bill items, entered into Zoho by hand, never imported
through this pipeline at all. She sent an updated file,
`Conversion & Vendor final.xlsx`, to use instead of the earlier
`Conversion List.xlsx`.

Separately, the user pushed back hard on the whole design pattern:
*"I hate the idea of using these cross look up files to drive our
automation... at least [registered vs non-registered] must be
systematic rather than looking up an excel sheet."* Confirmed this is
already true and didn't need building: `build_import_rows()` already
filters on live Zoho GST data (`r[_RC_GST]`), never any file - the
conversion factor is the one field with a genuine "nowhere else to get
this" justification, agreed by both the user and (implicitly) Yamuna's
own email.

**Opening the new file caught a real formula bug, not just a shape
change.** New file's `Conversion` sheet: `Item Name, SKU, Zoho, Odoo` -
no UOM column at all (single row per SKU, unlike the original file's
multiple UOM-keyed rows). Checked `BOGO` (Bottle gourd) again - the
exact SKU doc 3's own text uses as its worked example with a KNOWN
correct answer (factor 0.6) - and found `Zoho=1000, Odoo=600`. The
RATIO `600/1000 = 0.6` matches exactly; the raw `Odoo` column value
(600) does not. This means the PREVIOUS fix (same day, entry below)
- "the Odoo column is the direct multiplier" - was itself wrong. It
had produced the right number (0.6) for the old file's `BOGO`/"Pcs" row
only because that row's `Zoho` value happened to also be 0.6, making
"raw Odoo value" and "Odoo/Zoho ratio" indistinguishable in that one
test case. Never independently re-verified with a case where the two
formulas would disagree - this new file's `BOGO` row (`Odoo=600` vs
ratio `0.6`) is exactly that disambiguating case, and it settled it.

**Fix**: `load_conversion_lookup()` rewritten again -
`factor = odoo_value / zoho_value` (a ratio), not the raw `Odoo` column
value. Also generalized to handle BOTH real file shapes seen so far
without needing to know in advance which one is loaded: scans every
sheet for `sku`/`zoho`/`odoo` headers (naturally skips a
"Registered Vendors" sheet entirely - no matching headers there, and
deliberately never given special-case code to read it, per the "GST
must stay systematic" point above); keys on `(SKU, UOM)` if a UOM
column exists, `SKU` alone if it doesn't; added
`_parse_leading_number()` to handle real cells like `"2 Pcs"` or
`"5 pcs"` instead of a plain number (seen in the new file - `RABA`/Raw
Banana, `DRUM`/Drumstick, `BAEN`/Banana Neantharam). `build_import_rows()`
now tries the `(SKU, UOM)` key first, falls back to `SKU` alone, so
either file shape works without the caller needing to know which one
was loaded.

**Verified against both real files before shipping** (not just
re-reading the code): new file - `BOGO` -> 0.6, `CHOW` -> 0.25, `RABA`
(`"2 Pcs"`/`"1 Pcs"`) -> 0.5, `DRUM` (same pattern) -> 0.5, `BAEN`
(`"5 pcs"`/`1000`) -> 200.0, all computed directly from the real
workbook's own cells; old file - still loads correctly via its
`(SKU, UOM)` shape, unaffected, confirming backward compatibility
wasn't broken by this rewrite. Rebuilt, re-scanned clean, smoke-tested.

**Pattern worth naming**: this is now the SECOND time a "confirmed"
conclusion in this codebase turned out to be right by coincidence
rather than by correct reasoning (the first: the sign convention for
the Reconciliation Adjustment column, caught by checking a SECOND real
example before trusting the first). A single matching test case that
doesn't distinguish between two competing hypotheses isn't
confirmation - it's agreement with insufficient evidence. Worth a
second, disagreeing test case before calling something "confirmed
against real data" anywhere in this project going forward, not just
finding one number that happens to match.

## 2026-08-30 (later) — Conversion List format was guessed wrong; fixed against the real file

User tried Stage 1 with the team's real conversion file
(`Conversion List.xlsx`, project root) and got "Could not find both a
'SKU Code' column and a 'Conversion Factor' column" - the original
`load_conversion_lookup()` was built to a GENERIC two-column shape
(SKU Code, Conversion Factor) that was never actually checked against
the real file, unlike almost everything else in this project. Opened
the real file directly once flagged:

- Row 1 is a title ("Conversion for Kg"), not the header row - the real
  header ("Name, SKU, UOM, B&C, Zoho, Odoo") is row 2. Hardcoding row 1
  was itself a second bug, same class as `verification_core.py`'s
  earlier "extra title row" handling - fixed the same way, by scanning
  for the header row instead of assuming row 1.
- The SAME SKU appears on MULTIPLE rows, once per UOM it can be ordered
  in - confirmed via "Parsley"/PARS: one row for UOM "Bun" (Zoho=0.1,
  Odoo=1.0) and a separate row for UOM "Kg" (Zoho=1.0, Odoo=1.0), with
  different factors. A SKU-only key would have silently picked
  whichever row happened to load last for a given SKU, wrong most of
  the time. Fixed to key on (SKU, UOM) together.
- Which column is "the" conversion factor, and what formula to apply,
  wasn't obvious from the real headers alone ("Zoho" and "Odoo", not
  "Conversion Factor") - resolved by finding `BOGO` (Bottle gourd) in
  the real file, the EXACT SKU doc 3's own text uses as its worked
  example with a KNOWN correct answer (factor 0.6, Odoo-side UOM
  "Pcs"). The real file's `BOGO`/"Pcs" row has `Odoo=0.6` - an exact
  match. Confirms: match on (SKU, Odoo-side UOM), use the "Odoo" column
  value directly as the multiplier (`Converted Quantity = Odoo Quantity
  x Odoo_column`). The "Zoho" column's exact role is NOT confirmed and
  is not used - flagged in the code rather than guessed at, same as
  every other genuinely-unconfirmed field in this project.

**Fix**: rewrote `load_conversion_lookup()` entirely against the real
file's confirmed structure (scanning for the header row, matching
"sku"/"uom"/"odoo" headers, keying by `(SKU upper, UOM lower)`), and
updated `build_import_rows()`'s lookup to build that same compound key
from each line's SKU code and Odoo UOM. Verified directly against the
real file before shipping - not just re-reading the code: `BOGO/pcs` ->
0.6, `BOGO/kg` -> 0.6, `PARS/bun` -> 1.0, `PARS/kg` -> 1.0, `WHSE/pac`
-> 1.0, `CHOW/kg` -> 0.25, all matching values read directly from the
real workbook's own cells. Rebuilt, re-scanned clean, smoke-tested.

## 2026-08-30 — Tab 4: Purchase Import (doc 3), two-stage design

Doc 3 (`3.Purchase_Import_Workflow.docx`, "GRN Consolidation & Zoho
Upload Workflow") automated as a new tab, inserted before Verification.
`purchase_import_core.py` is the new module - see its own module
docstring for the full per-phase breakdown of what's automated,
eliminated, and left deliberately manual; summarized here:

**Reused rather than rebuilt**: `build_import_rows()` calls
`reconciliation_core.build_reconciliation()` directly for the base
PO/GRN/Invoice join - no separate Odoo query logic duplicated. Doc 3
Phase 2 (Steps 4-5 - pulling GRN warehouse by warehouse across all 8
Odoo warehouses, then consolidating the exports) is eliminated
entirely, not built - that phase only exists to work around Odoo's UI
not offering a single "all warehouses" view; one API query already
covers every warehouse.

**Two real bugs caught before shipping, both via reasoning through the
math rather than trusting the first draft**:

1. `build_import_rows()` initially hardcoded `gst_lookup=None` when
   calling into `build_reconciliation()`, with a confused comment
   claiming this was deliberate. Actually backwards: passing `None`
   means GST is never populated for ANY row, so the "keep only
   non-registered vendors" filter (`if r[GST]: skip`) would never
   trigger - every vendor, registered or not, would have incorrectly
   passed through as in-scope for doc 3. Fixed by accepting a real
   `gst_lookup` parameter and threading it through properly - the GUI
   passes the same Zoho-live-or-none lookup Tab 3 uses.
2. Second-guessed the rounding-adjustment sign convention
   (`rounded_total - true_total`) mid-build, started to "fix" it to the
   opposite sign based on my own reasoning about what a Zoho Adjustment
   field probably means - then checked the real `Adj` sheet (found
   earlier this session, still in `Purchase Reconciliation
   19.08.26.xlsx`) before actually changing it: `P66019` (true 23907.5
   -> rounded 23908) shows diff **+0.5**; `P64426` (true 403.2 -> rounded
   403) shows diff **-0.2**. Both confirm the ORIGINAL sign
   (`rounded - true`) was already correct - reverted my own "fix" before
   it became a real regression. Grounded evidence beat my own untested
   assumption about Zoho's field semantics.

**Rounding rule** (`_round_half_up()`): doc 3 Step 15 describes it as a
two-step manual process ("round up first, then correct to round-down if
the overshoot exceeds 0.5"). Verified this is mathematically identical
to standard round-half-up (`ceil(v) - v > 0.5` <=> fractional part <
0.5 <=> round down is correct) before implementing it as one direct
function rather than replicating the two-step description literally.
Deliberately NOT implemented via Python's built-in `round()` - that
uses round-half-to-**even** (banker's rounding), which disagrees with
doc 3's stated rule on an exact `.5` case (`round(2.5)` is 2 in Python;
doc 3's rule always rounds `.5` up, giving 3) - confirmed this
divergence with a real test before trusting the custom
`math.floor(x + 0.5)` implementation over the built-in.

**Left deliberately manual** (see the module docstring for the full
reasoning on each): vendor name correction when Zoho has no exact match
(flagged blank, never fuzzy-matched); SKU cross-check against Zoho's
own Item master (no live Zoho Items API verified yet - SKU Code is
parsed directly from Odoo's product name instead, flagged as an
unconfirmed assumption); conversion factors (genuine business data with
no API source - optional file input, same pattern GST used before Zoho
was connected). **Step 21 (the actual Zoho upload) is never done by
this tool** - same boundary as doc 1's Bill creation and doc 2's V-Z
columns.

**GUI**: `PurchaseImportTab`, not a `DateRangeTab` subclass - Stage 2
takes no date range at all, just an Import file to read back, so the
two stages don't share that base class's shape. Two buttons, one shared
result box, `poll_queue()` distinguishes which stage produced a given
queue message via a `kind` tag (`done1`/`error1` vs `done2`/`error2`)
rather than using two separate queues.

**Overclaim caught while updating README.txt**: the Verification tab's
own description said it checks "any of the above tabs" - no longer
true now that there's a Tab 4 it doesn't actually support. Fixed in
both `README.txt` and `grn_tool_app.py`'s module docstring to say
"Tabs 1-3" explicitly, rather than leave a claim that quietly went
stale the moment Tab 4 was added.

Locally tested everything that doesn't need live Odoo/Zoho access
before shipping: `_split_sku_and_name()`, `_round_half_up()` (including
the exact-.5 divergence from Python's `round()`), a full
write-Import-then-read-it-back-into-Upload round trip with fake rows
shaped like the real function's output, and the Excel styling on both
output files. `build_import_rows()` itself (the live Odoo/Zoho pull)
has NOT been run against real data in this session - same "not yet
live-tested" caveat every other new Odoo-calling function in this
project starts with, until a real run confirms it.

Rebuilt, re-scanned clean with Windows Defender, smoke-tested.

**Follow-up, same day**: checking `grn_tool_error_log.txt` after leaving
this build running for the user to try revealed Stage 1 had already
been exercised for real - three attempts to browse a Conversion Factors
file without the right headers, each correctly rejected by
`load_conversion_lookup()`'s own validation (not a crash, not a wrong
guess). But `run_stage1_worker()`'s exception handling was routing
`pic.PurchaseImportError` through the generic `except Exception`
branch instead of the clean one-liner branch `OdooConnectionError`/
`ZohoConnectionError` already get - meaning the user saw the scarier
"Something went wrong ... A detailed log was saved" wrapper around a
message that was already written to be safe and clear on its own.
Fixed by adding `pic.PurchaseImportError` to the first `except` clause
(Stage 2's `run_stage2_worker()` already had this right - only Stage 1
was missed). Rebuilt, re-scanned clean, smoke-tested again.

## 2026-08-29 (very truly latest) — Tab 3's Date column was rendering in the wrong convention

User compared two screenshots side by side: our Reconciliation output
showed "8-20-2026" (month-first), the real reference sheet showed
"19-08-2026" (day-first). Checked directly rather than guessed at from
the earlier "matches the real sheet" claim: the real `Reconcile` sheet's
Date column has raw XML format code `'mm-dd-yy'`, which reads
month-first literally - but this is Excel's locale-ADAPTIVE built-in
"Short Date" format, which renders using the VIEWING machine's Windows
regional settings, not the literal format string. On Bhoomi's own
India-locale machines that renders as DD-MM-YYYY - confirmed by the
real screenshot, and independently backed by doc 2's own SOP text
("your organisation's standard date format (e.g. DD-MM-YYYY)").

Re-checked doc 1's real sheet ("Daily GRN vs Invoice
reconciliation.xlsx") at the same time, since the earlier "m/d/yyyy"
finding was made without knowing about this locale-adaptive-format
possibility - confirmed it's a literal, explicit `'m/d/yyyy'` format
code there (not locale-adaptive), so that one's genuinely,
deliberately month-first and was already correct. These are two
different real documents with two different real conventions - not a
single "correct" answer to unify, so `grn_core.py`'s shared
`DATE_FORMAT` (used by Tabs 1-2) was left untouched.

**Fix**: added `RECONCILE_DATE_FORMAT = "dd-mm-yyyy"` in
`reconciliation_core.py`, set explicitly rather than relying on any
locale-adaptive built-in format ID, so Tab 3's Date column renders
identically as DD-MM-YYYY regardless of which machine opens the file -
more robust than the real sheet's own approach, not just a copy of it.
Verified via a real write+read round-trip before rebuilding. Rebuilt,
re-scanned clean, smoke-tested.

## 2026-08-29 (truly latest) — renamed to "Bhoomi Purchase Automation Tool", white-and-green theme

Two requests, same message: rename the app (scope had grown past "GRN"
specifically once doc 2 and Verification landed), and retheme the UI to
match the logo instead of the original blue accent colour.

**Rename**: `APP_TITLE` in `grn_tool_app.py` changed to "Bhoomi Purchase
Automation Tool" - this is the window title and in-app header text.
Exe rebuilt with `--name "Bhoomi_Purchase_Automation_Tool"`; the old
`Bhoomi_GRN_Tool.exe` deleted rather than left alongside the new one
(two exes with different names for the same tool would just be
confusing about which to run). Deliberately did NOT rename anything
under the hood - `grn_core.py`, `grn_tool_settings.json`, and
critically `%APPDATA%\BhoomiGRNTool\config.json` (the Odoo/Zoho
credential store) all keep their original names, since renaming that
last one specifically would have broken the Zoho connection already set
up on this machine, requiring the whole grant-token dance to be redone
for no real benefit - the folder name is an invisible implementation
detail nobody using the app ever sees.

**Colour theme**: user asked for white and green, "the correct theme
for Bhoomi logo" - rather than pick a generic green, sampled the actual
logo file directly (`bhoomi_logo.png`) via Pillow: counted every
non-background, non-text-black pixel and found the dominant colour
clustering tightly around `#40673B` (4000+ matching pixels, checked
both as exact top-10 colours and bucketed by hue family to make sure
nothing else dominant was missed) - that's `BRAND_GREEN`. A secondary
brown/maroon (`#66453E`, used in the mark's outline) was also found and
kept as `BRAND_BROWN`, defined but not applied anywhere yet since the
request was specifically white-and-green.

Applied via:
- `root.tk_setPalette(background=BG_WHITE, foreground="#222222", activeBackground=BRAND_GREEN, ...)` -
  sets the default for every CLASSIC tk widget (Frame/Label/LabelFrame)
  used throughout this app in one call, rather than needing `bg=...` on
  each of the dozens of individual widget constructors scattered across
  every tab class.
- Every button's old `bg="#1F4E78"` (the original blue) replaced with
  `bg=BRAND_GREEN` (plus `activebackground=BRAND_GREEN_DARK` for a
  pressed-state shade of the same hue) - one `replace_all` sweep across
  all 5 run/save buttons (Setup, Pull GRN Data, GRN Review Report,
  Purchase Reconciliation, Verification), not touched individually.
- Result-text boxes' `bg="#FAFAFA"` (near-white) changed to the exact
  same `BG_WHITE` used everywhere else, for consistency.
- `ttk.Style` for the Notebook tab strip (a SEPARATE styling system from
  `tk_setPalette` - ttk widgets don't inherit from it) - switched to the
  "clam" theme specifically, since Windows' native ttk themes
  ("vista"/"winnative") are known to largely ignore custom tab-background
  colour overrides regardless of what's configured; "clam" is the
  standard cross-platform theme that actually respects them.

**Not visually confirmed by us** - no way to screenshot a native Windows
window from this session, so this was built and shipped based on
tkinter's documented behaviour and the exact sampled hex values, not a
visual check. Worth a look once running to confirm the "clam" ttk theme
in particular doesn't look out of place next to Windows' native window
chrome, and that BRAND_GREEN reads well as a button colour rather than
just correct-in-theory.

Rebuilt (new exe name), re-scanned clean with Windows Defender, and
smoke-tested (stays running, no crash) before handing off.

## 2026-08-29 (final) — Verification tab (Tab 4), Zoho Setup simplified, Bhoomi icon

Three separate requests, same session.

**Tab 4: Verification** (`verification_core.py`) - compares one of this
tool's own output files against a manually-prepared reference file for
the same report, and writes a Verification Report (matched/clean,
matched/different with both values + delta side by side, missing from
ours, extra in ours). This productizes the exact comparison done by
hand throughout this project's whole development (P58746, P60072, the
Aug 7-20 Reconciliation PO-set comparison earlier this same day) into a
button instead of a one-off script.

Three modes, one per automation tab (`pull_grn`, `review_report`,
`reconciliation`), each with a fixed key (columns that uniquely ID a
row) and a list of columns to compare, with the same +-1 numeric
tolerance used throughout this project. Column locations are found by
header TEXT, scanning every sheet in the reference workbook (not just
Excel's "active" one) for whichever has the best-matching header row -
same "locate by name, not position" rule as every other extractor here.

**Two real bugs found and fixed while building this, both via actually
running it against real files rather than trusting the design on
paper**:

1. **Sheet auto-detection needed a tie-breaker, not just a best-match.**
   First real test against `Daily GRN vs Invoice reconciliation.xlsx`
   (26 monthly tabs, all sharing identical headers) silently picked
   "July 24" for an August query - confidently wrong, not just blank.
   Fixed: `_find_best_sheet()` now detects a genuine multi-way tie and
   **raises**, listing every tied sheet name, rather than picking one -
   the user renames/hides sheets to disambiguate, since there's no
   reliable signal (this tool collects no date range on this tab) to
   pick correctly on its own. A second real test then hit a different
   kind of tie in `Purchase Reconciliation 19.08.26.xlsx` - `Reconcile`,
   `Import`, and `Odoo` sheets legitimately share many of the same
   headers (`Import` is literally built by copying `Reconcile`'s own
   columns, per doc 3) - a real tie, but `Reconcile` is unambiguously
   the right one for this mode. Added `ModeConfig.preferred_sheet_names`
   to break a tie in favour of a known-correct sheet name, used ONLY
   when there's already a tie - never to override an unambiguous match.

2. **Header row styling landed on the wrong (blank) row.** Verified via
   an actual round-trip read-back before shipping (not assumed correct
   from the code alone): `ws.append([])` for the blank spacer row above
   the header row silently advances openpyxl's internal write cursor
   without updating `ws.max_row` until something with real data is
   appended past it. Computing `header_row_idx = ws.max_row + 1` BEFORE
   appending the header row landed one row early, so `HEADER_FONT`
   (bold) was applied to the still-blank spacer row instead of the real
   header row, which silently kept the workbook's plain default font.
   Fixed by reading `header_row_idx = ws.max_row` AFTER the header
   append, same pattern already used correctly for data rows elsewhere
   in this codebase - confirmed fixed via the same round-trip read-back.

**Zoho Setup simplified**: removed the Client ID/Secret/Refresh Token
entry fields and Connect button from the Setup tab's Zoho section
entirely - now just a status line + "Clear saved connection" button.
User's own reasoning: since `zoho_get_refresh_token.py` already saves
the connection directly (see the entry above this one), and
`config.json` can just be copied machine-to-machine, having a second,
GUI-based way to do the same thing only invited confusion about which
path to use. `on_save_zoho()` and its three input StringVars were
removed from `grn_tool_app.py` entirely, not just hidden.

**Bhoomi logo on the exe**: user supplied the real logo (green sprout
mark, "bhoomi farms" wordmark). Converted to a multi-resolution
`bhoomi_icon.ico` (16/24/32/48/64/128/256px) via Pillow, applied with
PyInstaller's `--icon` flag. One build snag: a relative `--icon` path
resolved against the `workpath` (`build/`) directory instead of the
current directory and failed with `FileNotFoundError` - fixed by using
an absolute path instead.

**Follow-up (same day): first logo source was too small/low-res.** The
first image used (a 250x230 circular badge crop) wasn't rendering
clearly. User supplied a second, larger, cleaner source (446x448,
square, white background) - `bhoomi_icon.ico` regenerated from that one
instead, same sizes/process. If this needs doing again, prefer the
largest, least-cropped version of the logo available - a small source
upscaled to 256px will look soft no matter how it's converted.

**Security check, same session**: user asked directly whether the exe
could carry a virus, given it triggers Windows SmartScreen's "Windows
protected your PC" warning on first run (already documented in
README.txt as expected/normal for an unsigned PyInstaller exe). Ran an
actual Windows Defender scan (`Start-MpScan -ScanPath ... -ScanType
CustomScan`, `Get-MpThreatDetection`) against the built exe rather than
just asserting it's safe - clean, no detections, both on the
pre-existing build and the freshly rebuilt one with the new icon.
Worth re-running this same check after any future rebuild, not assuming
a past clean scan carries over to a new binary.

Rebuilt and smoke-tested with all changes together.

**Follow-up: `--icon` alone doesn't make the logo visible in the running
app.** User reported still seeing the default Tk feather icon in the
titlebar after the rebuild above. Root cause: PyInstaller's `--icon`
flag only sets the icon Explorer/taskbar show for the **.exe file
itself** - the actual titlebar/taskbar icon of a *running* tkinter
window is a completely separate thing, set at runtime via
`root.iconbitmap()`, which nothing in `grn_tool_app.py` was calling.
Fixed by adding that call in `main()`.

Also added `resource_path()` in `grn_tool_app.py` - deliberately
different from `app_dir()`: `app_dir()` returns where the .exe file
itself lives (for writing output/settings the user should find next to
the program), while `resource_path()` returns PyInstaller's runtime
unpack location (`sys._MEIPASS`) for reading something bundled INSIDE
the exe via `--add-data`, like this icon. Conflating the two would have
looked fine when run from source (`__file__`'s directory happens to
hold both) and then silently failed once frozen, since `_MEIPASS` and
the .exe's own directory are different locations.

**Further follow-up, same conversation**: user then asked directly
"can I see the logo within the UI" - clarified that up to this point the
logo only ever appeared as a small titlebar/taskbar icon, never inside
the window's own content, which is easy to miss. Added a second,
larger rendering: a 72x72 PNG (`bhoomi_logo.png`, resized via Pillow's
LANCZOS filter for a clean downscale, not tkinter's own cruder
`subsample()`) shown directly in the header next to the "Bhoomi GRN
Tool" title text. Loaded via `tk.PhotoImage` (Tk 8.6+ supports PNG
natively - confirmed working via a quick non-GUI load-only check before
touching the real build, so no Pillow/ImageTk runtime dependency needed
for display, only for the one-time resize). Kept as `root.logo_img`
specifically to hold a strong reference - a `tk.PhotoImage` with no
surviving Python reference gets garbage-collected and the label's image
silently vanishes, a well-known tkinter gotcha, guarded against here
rather than discovered the hard way after shipping.

Both `bhoomi_icon.ico` and `bhoomi_logo.png` are bundled via two
separate `--add-data "...;."` flags (one per file) on top of the
existing `--icon` flag. Re-scanned this rebuild with Windows Defender
again before considering it done - see the entry above on why that's
worth repeating for every rebuild, not just the first one.

## 2026-08-29 (yet later) — PO discovery was Receipts-based, wrong direction for doc 2; fixed to date_order

Real comparison, user-driven: ran Tab 3 for 2026-08-07 to 2026-08-20 (the
date span found inside the real `Purchase Reconciliation 19.08.26.xlsx`
Reconcile sheet's own Date column) and got 3,231 rows / 1,776 distinct
POs, against the real sheet's 514 rows / 292 POs - roughly 6x too many.

**Root cause, confirmed by comparing the two PO sets directly** (239
POs in both, 53 only in the real sheet, 1,537 only in ours):
`build_reconciliation()` discovered which POs to include the same way
`grn_core.py` does for doc 1 - "which POs had a completed Receipt in
this date range" (`_receipts_domain()`). That's correct for doc 1
(genuinely about Receipts), but doc 2 is about **Purchase Orders scoped
by their own order date** - copying the Receipts-based approach broke in
both directions:
- **Pulled in POs that don't belong**: checked several of the 1,537
  "extra" POs directly (`P60817`, `P61113`, `P61117`, etc.) - all
  ordered 2026-07-10 to 07-13, a full month before the requested window,
  but showing up because they happened to receive a *delayed* Receipt
  inside Aug 7-20.
- **Omitted POs that should be there**: a PO with zero completed
  Receipts yet is invisible to Receipts-based discovery by definition,
  even if it was genuinely ordered inside the window - plausibly
  explains some/all of the 53 real-sheet POs we were missing.

**Fix**: PO discovery now queries `purchase.order` directly, filtered on
`date_order` within the requested range (same UTC/IST boundary-shift
subtlety `date_done` already needed - `date_order` is transmitted in
UTC too, via the same `_utc_bounds()` helper). No `stock.picking` query
is needed in this function at all anymore - `qty_received` is already a
running aggregate Odoo maintains directly on the PO line, so Receipts
never actually needed querying separately for this tool's purposes once
PO discovery stopped depending on them.

**Also fixed while touching this code**: the `Date` column (`date_order`)
was being written to the sheet as a raw UTC string, both un-shifted to
IST (same class of bug `IST_OFFSET` already exists to prevent
elsewhere) and as literal text rather than a real datetime - meaning the
column's `DATE_FORMAT` styling was silently a no-op, since Excel number
formats don't affect text cells. Fixed to parse + shift + store as a
real `datetime`, verified locally: cell type is now `datetime.datetime`
and `number_format` (`m/d/yyyy`) actually applies.

**Follow-up (same day): re-tested, recall was already perfect but
precision wasn't.** Real re-run (2026-08-07 to 2026-08-20) after the
date_order fix above: 3,770 rows / 2,131 distinct POs vs the real
sheet's 514 rows / 292 POs - looked like it got worse, not better.
Direct PO-set comparison (not eyeballing) told a different story: **all
292 real POs were present with zero missing** - the date_order fix
fully solved the "missing PO" half of the original bug. The remaining
gap was pure precision: 1,839 extra POs that don't belong. Confirmed via
a concrete example (`P66768`, date_order 2026-08-19 16:11:33 -
genuinely inside the window, but not in the real sheet at all) - this
is very likely a PO that was never actually confirmed in Odoo (still
Draft or pending approval), which the finance team's manual export
implicitly excludes (a PO can only get a Receipt after confirmation, so
the OLD Receipts-based discovery accidentally filtered this out too -
removing it in favour of pure date_order also removed that accidental
filter).

**Fix**: added `["state", "not in", ["draft", "cancel"]]` to the
`purchase.order` query. Unlike most fixes in this codebase, this one is
reasoned from Odoo's standard PO lifecycle (draft -> sent -> to approve
-> purchase -> done -> cancel), NOT directly confirmed against this
account's real state values - doc 2's own text doesn't specify exact
states either (Phase 1, step 4.1 just says "apply any date range or
status filters needed," left generic since a human does this by eye).
Rebuilt and smoke-tested; **not yet re-verified against the real sheet
with this specific fix** - that's the next thing to check once the user
re-runs Tab 3 for the same window.

## 2026-08-29 (latest) — Tab 3 live-tested against real Odoo data; Tab 4-equivalent added: live Zoho GST lookup

**Tab 3 first real run** (`Purchase Reconciliation 2026-08-01 to
2026-08-31.xlsx`, 6,613 rows): both fields flagged as unconfirmed
assumptions when `reconciliation_core.py` was first written resolved
correctly with no "Invalid field" error - `date_order` (Date, column C)
and `categ_id` (Product Category, column F) both populated real,
sensible values across the whole run. No longer flagged as assumptions.

Also checked **Category (column B)** specifically, since every sample
row in the first few rows happened to be blank and that looked
suspicious at first glance: scanned the full 6,613-row output and found
3,871 rows DO have it populated (`"(FOBO)"`, `"(fobo)"`, etc.) - the
blank ones are simply POs that genuinely don't carry a parenthetical
suffix on their Odoo display name, not a bug in `_po_category_suffix()`.
Confirms the suffix-extraction approach (reusing the same split already
proven for clean PO numbers) works correctly on live, real data, not
just the one sample row it was designed against.

**Live Zoho vendor/GST lookup added** (`zoho_core.py`), replacing the
file-browse-only approach for Phase 7. Set up via Zoho's "Self Client"
OAuth flow (API Console > Self Client > scope `ZohoBooks.contacts.READ`
or broader) - chosen over the other client types because this tool is
an unattended background script on one machine for one account, the
same shape as Odoo's static-API-key setup, not a browser-redirect flow.

Confirmed live (not assumed) against a real API response
(`contact_id=277431000008356629`, vendor "A.R.Timbers"):
- Organization ID (`60004288864`, "Bhoomi India Agtech Pvt Ltd") -
  discovered automatically via `GET /books/v3/organizations` rather than
  asking the user to find and type it in themselves.
- Vendor display name -> `contact_name` (falls back to `vendor_name`,
  then `company_name` - all three were identical on the one real record
  checked).
- GSTIN -> `gst_no` (confirmed exact value `"33BLDPA1912Q1ZB"` for that
  vendor; blank for an unregistered vendor, same treatment as the
  file-based lookup - never fabricated).
- `contact_type=vendor` query filter confirmed to correctly scope to
  vendors only.

**OAuth setup friction worth remembering** (in case this needs doing
again for a Client Secret rotation, or a second machine):
- Grant Tokens (from "Generate Code") are single-use and short-lived
  (minutes) - reusing one from a prior failed attempt, or letting real
  time elapse across a back-and-forth troubleshooting session, both
  produce `invalid_code`. Always generate a fresh one immediately before
  the exchange, not a "let me try this one from a few minutes ago"
  retry.
- `invalid_client_secret` -> copy the secret via the console's copy
  icon, don't retype it by hand (the exchange script's Client Secret
  prompt is hidden/masked, so a transcription typo is invisible).
- A `code=57 / "You are not authorized to perform this operation"` on
  the `/organizations` call specifically meant the granted scope
  (`ZohoBooks.contacts.READ` alone) didn't cover that endpoint - fixed
  by regenerating with `ZohoBooks.fullaccess.all` instead. If that
  broader scope still failed the same way, next suspect would have been
  the Zoho user's own Books role/permissions, not scope - wasn't needed
  here since `fullaccess.all` resolved it.
- Confirmed `accounts.zoho.in` (not `.com`) is the right accounts
  domain for this org - an `invalid_client` (not `invalid_code`) on a
  `.com` attempt with the same Client ID is what confirmed this.

**Credential storage**: added to the SAME shared
`%APPDATA%\BhoomiGRNTool\config.json` file the Odoo key already used
(`zoho_client_id`, `zoho_client_secret`, `zoho_refresh_token`,
`zoho_org_id`, `zoho_org_name`, `zoho_domain`). **Found and fixed a real
bug while wiring this up**: `grn_core.py`'s `save_api_key()` and
`clear_saved_api_key()` did a blind overwrite/delete of the whole config
file rather than merging - harmless back when the file only ever held
the Odoo key, but the moment the file became shared with Zoho's
credentials, re-saving or clearing the Odoo key would have silently
wiped out any saved Zoho connection. Fixed both to load-merge-write
instead of overwrite (`_load_full_config()` + merge), verified with a
regression test covering all four combinations (save Odoo after Zoho,
clear Odoo preserves Zoho, re-save Odoo preserves Zoho, clear Zoho
preserves Odoo) before shipping.

**GUI**: `SetupTab` gained a second section ("Zoho API") - Client
ID/Secret/Refresh Token fields and a Connect button that validates live
(fetches an access token + organization list) before saving anything,
so broken credentials never get saved silently. `ReconciliationTab`
now prefers a live Zoho pull over the file-browse fallback whenever
`zc.has_saved_credentials()` is true - the file picker still works as a
fallback if Zoho isn't connected on a given machine.

**Kept**: `zoho_get_refresh_token.py` - a standing utility, not a
one-off, since a fresh refresh token will be needed again whenever the
Client Secret is rotated or the connection is set up on a second
machine. **Deleted**: `zoho_test_contacts.py` - its sole purpose (field
discovery) is done and permanently documented above; same
investigate-then-delete pattern as every other one-off diagnostic in
this project.

**Follow-up (same day): the finance team can't run this OAuth dance
either, same reasoning as everything else in this project.** User's own
framing: *"these things the finance team cannot do."* The original
version of `zoho_get_refresh_token.py` only printed the Refresh Token to
the console for someone to then copy-paste into the Setup tab's Zoho
fields - two manual steps, and the second one (opening the GUI, pasting
three values) was pure friction with no reason to exist, since the
script already has everything it needs to finish the job itself.

**Fixed**: `zoho_get_refresh_token.py` now calls
`zoho_core.connect_and_save()` directly after getting the Refresh Token
- same validate-before-save call the Setup tab's "Connect" button uses.
The whole flow is now: a technical person runs one script, once, on one
machine - and Tab 3 works silently forever after for the finance team,
with zero GUI interaction required, exactly matching how the Odoo API
key already works (set up once, invisible after that). The Setup tab's
Zoho fields are kept only as a manual fallback (e.g. pasting in a
Refresh Token generated some other way) - not the primary path anymore.
Setting this up on a second machine: either re-run the script there, or
copy the first machine's `%APPDATA%\BhoomiGRNTool\config.json` over -
mentioned explicitly in the script's own final output message so this
doesn't need rediscovering later.

**Not yet done**: the user was advised to rotate the Zoho Client Secret
after this successful test, since it passed through the chat session a
few times during setup - not yet confirmed done. If it is rotated, the
Setup tab's Zoho section needs reconnecting with the new secret (the
existing refresh token becomes invalid the moment the secret changes).

## 2026-08-29 (even still later) — scope trimmed per Yamuna, styling matches the real sheet exactly

Call with Yamuna: Invoice value, Vendor Bill Creation, and payment
tracking (Payment submission/processed date, Invoice Received) are
confirmed **not part of doc 1** at all - handled as a separate, later
process. Doc 1's own workflow closes out at GRN Value.

**Removed** from `REVIEW_HEADERS` / `build_review_report()`: Invoice
value, Vendor Bill Creation(Yes/No), Payment submission date, Payment
Processed Date, Invoice Received, Remarks - and the `amount_untaxed`
fetch/computation that only existed to populate the now-removed Invoice
value column. `amount_total` is still fetched from linked Bills - that
part stays, since it's what the GRN Value override fix (`P60072`, above)
depends on.

**Restyled to match the real sheet exactly**, checked directly rather
than guessed: opened `Daily GRN vs Invoice reconciliation.xlsx` and read
real cell formatting - headers are Calibri 11 bold with **no fill
colour at all** (just bold text, centered); body cells are Arial 11
plain; money columns use `#,##0.00`; dates use `m/d/yyyy`. Also
specifically checked whether their sheet colour-codes any mismatched
rows (tested against a real ~1,100 discrepancy, `P59410`) - it does
not, anywhere in the first 500 rows scanned. So this tool's own
red/green row-fill highlighting (`RED_FILL`/`GREEN_FILL`, the "crappy
pink" the user flagged) is removed entirely - `write_grn_output()` and
`write_review_output()` now use `HEADER_FONT`/`BODY_FONT`/
`DATE_FORMAT`/`MONEY_FORMAT` constants matching the real sheet, and
"Needs Review" text is the only flag, matching their own convention
instead of inventing a new one.

## 2026-08-29 (later still) — save-error message, and stale GUI copy left over from the scope trim

Found in `grn_tool_error_log.txt` after real use: `PermissionError` when
`write_review_output()` tried to save "GRN Review Report 2026-08-01 to
2026-08-31.xlsx" - the file was open in Excel at the time. The `except`
block was already catching this (`messagebox.showerror` in
`on_worker_done`, both tabs) so the app didn't crash, but it was showing
the raw Python exception text (`PermissionError: [Errno 13] ...`) to a
non-technical audience. Added `friendly_save_error()` in `grn_tool_app.py`
- detects `PermissionError` specifically and tells the user in plain
English to close the file in Excel and try again; falls back to the raw
message for anything else.

Also found two leftover references in `grn_tool_app.py`'s own on-screen
text to things removed in the scope-trim above, missed because that pass
only updated `README.txt`/`NOTES_technical.md`, not the GUI's own
strings: `ReviewReportTab.INSTRUCTIONS` still mentioned "real Invoice
value where a Bill already exists" (column no longer exists), and the
post-run summary still said "Clean (green)" / "Needs review (red)" even
though the red/green fill was removed in the same pass. Both fixed to
match current behaviour. Rebuilt and smoke-tested `Bhoomi_GRN_Tool.exe`
after these changes (two stale running instances from earlier testing
had to be closed first - likely what caused the original permission
error, since one of them probably had the output file open via Excel or
a lock).

## 2026-08-29 (latest) — Tab 3: Purchase Reconciliation (doc 2), grounded against a real live workbook

Doc 2 (`2.Purchase_Reconciliation_Workflow_Detailed.docx`) describes an
8-phase manual Excel process (PO export → Pivot → GRN sheet → chase
missing POs → variance flagging → Reconcile sheet Q-AC → GST validation
→ sign-off). Rather than build from the SOP text alone, found the
finance team's own real, currently-in-use file -
`Purchase Reconciliation 19.08.26.xlsx` (project root) - with sheets
`Reconcile, Import, Adj, Upload, Pivot, GRN, Reg Vendors, Odoo` matching
doc 2 almost exactly, and read its real headers and real formulas
directly via openpyxl (both `data_only=True` and formula views) instead
of assuming the SOP's own column-letter examples applied (doc 2 itself
warns they might not: "adjust if your own layout differs").

**Confirmed real findings, not assumed** (full detail in
`reconciliation_core.py`'s module docstring):
- Column **Q-T, AA formulas** read directly off a real filled row (`P66209`,
  row 236): `Q==A`, `R=I-O`, `S=H-M`, `T=K-N`, `AA=Z-P`. Doc 2's own text
  says these column letters are just an example - these are the real ones.
- **Category (B)** is not a distinct Odoo field - it's the parenthetical
  suffix Odoo appends to a PO's display name (`"P66352 (FOBO)"` →
  `"(FOBO)"`), the exact same suffix `grn_core.py` already strips off via
  `.split()[0]` to get a clean PO number. No Text-to-Columns parsing
  needed for an API-driven version - it's the other half of a split we
  already do.
- **Column L ("Received Qty Total")** is mislabeled - checked 10 real
  rows with a genuine partial receipt and `L = K * I` exactly every time
  (a VALUE, not a second quantity). Kept the real sheet's own header text
  verbatim rather than "fixing" it, same principle as the MIS project's
  Low-Margin-SKUs GST% column note.
- **Invoice Price (O) uses a different convention than doc 1's GRN
  Value** - checked ~30 real rows, `O` always equals Unit Price (`I`,
  untaxed), with no GST multiplier applied, unlike `grn_core.py`'s
  `line_value()` for doc 1. This isn't a gap to "fix" by reusing doc 1's
  tax-multiplier logic - the real Bill-vs-PO price check in *this*
  workflow happens downstream at `AA` (manually-entered vendor bill
  amount minus this column), so `O`/`P` are meant to reflect what the PO
  says, not the Bill.
- **GST (AC)** doesn't come from Odoo or from the internal `Reg Vendors`
  sheet (just a bare name list, unused by the live formula) - the real
  `AC` formula is `=VLOOKUP(D,[External]Vendors!F:G,2,)`, and reading the
  workbook's own `xl/externalLinks/` cache confirmed the external file's
  actual header row: `Display Name` / `GST Identification Number
  (GSTIN)` - a Zoho vendor export, confirming doc 2 Phase 7. No live
  Zoho API connection exists yet, so `reconciliation_core.load_gst_lookup()`
  takes that same export file as a manual input instead (same download
  step already done today, just no external-link fragility or manual
  VLOOKUP) - located by header text, not a fixed column letter, same
  "locate by name not position" rule as everywhere else in this project.

**Deliberately left manual** (not automated, not guessed): `U` (Reasons
For T Qty), `AB` (Remarks) - same as doc 1's unanswered-variance
convention. `V-Z` (Vendor Inv No./Date/Qty/Price/Amt) - doc 2's own text
says these come from "referring to the corresponding Registered vendor
invoice/bill," which reads as a deliberate human cross-check against the
*actual* document, not a restatement of what Odoo already has on file.
Auto-filling these from Odoo's Bill records would quietly remove the one
control this workflow has for catching a case where Odoo's own record
doesn't match the real invoice - so they're left as blank input cells,
with `AA` written as a **live Excel formula** (`=Z{row}-P{row}`, not a
static value) so it recalculates the moment someone fills `Z` in by hand.

**Also eliminated by design, not built**: doc 2 Phase 4 (chasing #N/A
VLOOKUPs, re-searching Odoo one PO at a time for anything missing from a
partial manual export). A single live query for the full date range has
no partial-export gap to chase - there's nothing to automate here
because the problem it solves doesn't exist in this design.

**Genuinely unconfirmed, flagged rather than silently assumed** - this
module was written without a live Odoo connection available in this
session (unlike `grn_core.py`, iterated against real API responses over
many rounds): the **Date (C)** column is assumed to be the PO's
`date_order` field - doc 2 and the real sheet don't make the exact
source explicit. **Product Category (F)** is assumed to come from the
product's own `categ_id`. Both need confirming on the first real run -
if either raises an "Invalid field" error, that's this exact assumption
surfacing, not a bug to route around; fix the field name and re-run.

**New sheets found in the real workbook that are NOT doc 2** -
`Import`, `Adj`, `Upload` - traced to doc 3
(`3.Purchase_Import_Workflow.docx`) instead, confirmed by matching real
headers/content against doc 3's own step text (e.g. `Upload`'s columns
are literally Zoho's Bill-import template, matching doc 3 Step 13). Not
built here - doc 2 and doc 3 are one connected pipeline (doc 3 Step 1-2
explicitly starts *from* the Reconcile sheet's GST column, filtering to
unregistered vendors), but the user asked to finish doc 2 first and
handle doc 3 separately later.

**GUI**: `ReconciliationTab` in `grn_tool_app.py`, third tab, same
`DateRangeTab`-style layout as the other two plus one extra control - a
"Browse..." file picker for the optional Zoho vendor GST export (skips
GST entirely if left blank, never fabricates a GSTIN). Rebuilt and
smoke-tested `Bhoomi_GRN_Tool.exe` after adding it.

**Not yet done**: a live test run against real Odoo data (no API key in
this session) - the two flagged assumptions above (`date_order`,
`categ_id`) need confirming this way before this tab's numbers can be
trusted the way doc 1's tabs already are.

## 2026-08-29 (still later) — GRN Value now prefers the real Bill's total when one exists

Found via `P60072` (user-reported: sheet showed GRN Value 22,000, we
showed 20,000): the PO line's `price_unit` was still 200 (the original
order price), but the real linked Bill's line showed `price_unit = 220`
- the price had been corrected directly on the Bill, and Odoo never
propagates a Bill-line edit back to `purchase.order.line`. Same class of
gap as the earlier `qty_invoiced` vs `qty_received` fix - a Bill can
diverge from the PO after creation, and only reading the PO side misses
it entirely, whether the divergence is in quantity or price.

**Fix**: `build_review_report()` now fetches both `amount_total` and
`amount_untaxed` from every linked Bill, and uses `amount_total` as GRN
Value directly whenever a real Bill exists (`real_bill_total`),
falling back to the `qty * price_unit` line-based estimate
(`estimated_bill_value`) only when nothing has been billed yet. Checked
against every previously-validated PO (`P58746`, `P59462`, `P60615`,
`P60741`, `P63458`) before shipping this - the real Bill's `amount_total`
already matched the old estimate in every one of those cases, so this
is a strict improvement, not a risk of regressing anything already
confirmed correct.

## 2026-08-29 (even later) — Setup tab replaces the environment variable entirely

The finance team can't run PowerShell, and a real Windows environment
variable turned out to be genuinely unreliable even with a technical user
driving it during this project's own setup (a newly-set variable isn't
visible to already-running processes - including Explorer - until
Explorer is restarted or the user signs out; `Test-Path env:X` and
`[Environment]::GetEnvironmentVariable(X, "User")` can disagree with each
other for exactly this reason, which is what actually happened here).

**Replaced with**: a private per-user settings file instead -
`grn_core.py`'s `save_api_key()` / `load_saved_api_key()` /
`get_api_key()` / `CONFIG_FILE`. Lives at
`%APPDATA%\BhoomiGRNTool\config.json` - deliberately NOT inside this
project's own folder, so the key can never get swept up if someone zips
the whole `Purchase` folder to share it. Not encrypted - same practical
secrecy level a Windows env var would have had - but it sidesteps the
propagation problem entirely, since the app just reads its own file on
startup rather than waiting on Windows to notice a system-wide change.
`get_api_key()` still falls back to a real `ODOO_API_KEY` env var if one
exists (keeps this dev machine's original setup working unchanged).

**GUI**: `SetupTab` in `grn_tool_app.py` - a masked entry field (with a
"Show" checkbox), Save/Clear buttons, and a status line. `main()` opens
directly on this tab if `has_saved_api_key()` is false, so a first-time
user can't miss it. Saving immediately sets `os.environ["ODOO_API_KEY"]`
too, so the other tabs work right away with no restart needed - solves
the exact "reopen a fresh terminal" friction the original env var setup
had, permanently.

**`requirements.txt`** added - `openpyxl` + `pyinstaller`, needed only to
rebuild this tool from source. The `.exe` itself needs nothing installed
on the machine that runs it; PyInstaller `--onefile` bundles Python and
every dependency directly into the executable.

## 2026-08-29 (later) — rebuilt as a GUI, all debug scripts removed

The finance team can't run Python scripts from a terminal, so this was
restructured the same way the Purchase Converter Tool was: a single
`.exe`, no install, two tabs.

**Current file layout** (everything else from earlier development was
deleted):
- `grn_core.py` — all the actual logic (`pull_grn()`,
  `build_review_report()`, plus the write-output functions), with every
  verified fix from earlier development folded in and documented inline.
  No CLI, no `argparse` — pure importable functions, using a `log()`
  callback instead of `print()` so the GUI can show progress, and raising
  `OdooConnectionError` (a message safe to show a non-technical user)
  instead of `sys.exit()`.
- `grn_tool_app.py` — the tkinter GUI. Two tabs (`PullGrnTab`,
  `ReviewReportTab`) share a `DateRangeTab` base class; both run their
  Odoo calls in a background `threading.Thread` (API calls can take
  seconds to over a minute for a wide range) and drain progress into the
  result box via a `queue.Queue` polled with `root.after()` — tkinter
  widgets aren't thread-safe to touch directly from a worker thread.
  Includes a `ConnectionBar` ("Test Connection" button) as the GUI
  replacement for the old standalone connection-test script.
- Build the same way as the Purchase Converter Tool, now with the
  Bhoomi icon/logo (added later - see the dated entries above) and
  under its current name (renamed from `Bhoomi_GRN_Tool` - see the
  rename entry above):
  ```
  python3 -m PyInstaller --onefile --windowed --name "Bhoomi_Purchase_Automation_Tool" \
    --icon "<absolute path to bhoomi_icon.ico>" \
    --add-data "<absolute path to bhoomi_icon.ico>;." \
    --add-data "<absolute path to bhoomi_logo.png>;." \
    --distpath "." --workpath "build" --specpath "build" grn_tool_app.py
  ```
  All of `--icon` and both `--add-data` paths need to be ABSOLUTE - a
  relative one resolves against PyInstaller's `workpath` (`build/`), not
  the current directory, and fails with `FileNotFoundError` (hit this
  once, documented above). `--icon` alone only sets the .exe FILE's own
  icon (Explorer/taskbar shortcut) - the two `--add-data` flags are what
  actually bundle the files inside the exe so `grn_tool_app.py`'s
  `resource_path()` can find them at runtime for the window's own
  titlebar icon and the in-UI logo. Then delete `build/` and
  `__pycache__/`.

**Deleted** (all their logic was folded into `grn_core.py` first, and
every real finding from using them is preserved in this file's history
below): `pull_grn.py`, `review_report.py`, `test_connection.py`, and
every one-off `investigate_*.py` / `check_*.py` / `find_*.py` diagnostic
script written during development (`investigate_steps_6_to_12.py`,
`find_warehouse_out_example.py`, `check_mismatch_pos.py`,
`check_remaining_mismatches.py`, `investigate_negative_diffs.py`,
`check_tax.py`, `investigate_P58746.py`, `investigate_P59462.py`,
`investigate_invoice_outliers.py`). These were one-off diagnostics for
finding the bugs described below, not part of the finished tool — if a
similar investigation is ever needed again, write a fresh throwaway
script the same way rather than resurrecting these; they were tied to
specific PO numbers from one month's test data, not reusable.

Sections below predate this reorganization and describe `pull_grn.py` /
`review_report.py` by name in places — the logic they describe is
unchanged, just now living in `grn_core.py`'s `pull_grn()` and
`build_review_report()` functions.

## Connection

- Odoo 16 Community, XML-RPC API (`/xmlrpc/2/common` for `authenticate`,
  `/xmlrpc/2/object` for `execute_kw`) — confirmed live via
  `test_connection.py`, not assumed.
- `db='bhoomi_erp'`, `username='srinivasan.tk@bhoomifarmers.com'` —
  found via the browser console (`odoo.session_info.db`) and the user's
  Preferences screen, not guessed.
- `ODOO_API_KEY` read from the environment (`os.environ`) — never
  hardcoded, never logged, never printed by any script in this folder.
- Field names used (`date_done`, `name`, `origin`, `partner_id`)
  confirmed live via `fields_get()` on `stock.picking`, matched by
  their UI label text ("Date of Transfer" etc.) rather than assumed
  from the workflow doc's prose — same "verify, don't guess" approach
  used throughout this project's other tools.

## Two real bugs found and fixed during validation (2026-08-29)

Validated by pulling the exact same period (2026-07-01 to 2026-07-14)
that a real manual export (`../July 2026/odoo - GRN report 1st to 14th
july.xlsx`) already covers, then diffing the two files' Reference sets
directly — not just comparing row counts, which would have missed both
of these.

**Bug 1 — timezone.** First pull returned 1511 rows vs. the manual
file's 1500 real receipts (1518 total minus 18 non-receipt rows found
in bug 2). Diffing the two sets showed exactly 2 real receipts missing,
both around 05:03-05:04 in the morning. Odoo's API transmits `date_done`
in UTC; this account's timezone is Asia/Calcutta (UTC+5:30, confirmed
from the Preferences screen) and the manual UI export displays/filters
in that local timezone. A receipt at 05:03 local time is 23:33 the
*previous day* in UTC — a naive `date_done >= '2026-07-01 00:00:00'`
UTC comparison silently drops any local-morning receipt before ~05:30.
Fixed by converting the requested local calendar-day boundaries to UTC
before querying (`IST_OFFSET = timedelta(hours=5, minutes=30)` in
`pull_grn.py`), and converting `date_done` back to local time on the
way out so the output file's displayed times match every other GRN
file used in this project.

**Bug 2 — Returns counted as Receipts.** After fixing bug 1, the pull
returned 1513 rows — 13 more than the manual file's 1500. Diffing again
showed all 13 extra rows had references like `WH/RET/01193` and an
`origin` of `"Return of WH/OUT/304590"`, with contacts like "MOKSH
ENTERPRISES...Swiggy" and individual names — these are **customer
returns** coming back into the warehouse, not vendor purchase receipts.
`picking_type_id.code = 'incoming'` doesn't distinguish "Receipts" from
"Returns" — both physically move stock into the warehouse, so Odoo
categorizes both under the same `incoming` code. Fixed by adding
`("origin", "not like", "Return of%")` to the domain — the same
`"Return of..."` pattern already found and excluded once before in the
manually-exported "Transfers" file tested earlier in this project
(different export method, identical underlying data-quality issue).

**After both fixes**: verified as an *exact* set match against the
manual file — not just a matching count of 1500, but the identical
1500 Reference numbers on both sides.

## Pagination

`search_read` is called in batches of `BATCH_SIZE = 2000` with
`offset`/`limit`, looping until the full `search_count` total is
fetched — defensive against wide date ranges returning more rows than
a single RPC call should reasonably carry. Not yet tested against a
truly huge range (e.g. a full year) — if that's ever needed, watch for
request timeouts and consider narrowing `BATCH_SIZE` further.

## Not yet built

- Steps 1, 6-7, 10-12 of doc 1 (search a specific PO, check vendor/PO
  value, warehouse in/out status, final verification) — could become
  additional read-only reporting functions in this same tool later,
  but weren't asked for yet.
- Step 8 (bill creation) — see README.txt. Requires its own explicit,
  separate authorization before ever being built, given it's a write
  into live financial records.
- No GUI — command-line only for now (`python3 pull_grn.py <from> <to>
  [--out path]`), matching this tool's current scope as a
  validation/testing utility rather than a finished finance-team-facing
  deliverable (unlike the Purchase Converter Tool, which is built as a
  `.exe` specifically for non-technical daily use).
