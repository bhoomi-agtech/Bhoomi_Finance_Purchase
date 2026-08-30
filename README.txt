BHOOMI PURCHASE AUTOMATION TOOL — HOW TO USE
================================

This program has a Setup tab plus FIVE working tools (tabs at the top):

  TAB 1: Pull GRN Data           — the raw GRN export, live from Odoo.
  TAB 2: GRN Review Report       — a fuller review report: Vendor, PO
         value, GRN value, and a "Needs Review" note for anything worth
         checking before someone manually creates a Bill in Odoo.
  TAB 3: Purchase Reconciliation — the doc 2 Reconcile sheet, live from
         Odoo: PO/GRN/Invoice line-by-line, with GST filled in from a
         vendor export you point it at.
  TAB 4: Purchase Import         — the doc 3 workflow: non-registered
         vendor purchases, consolidated and prepared for a Zoho Bill
         import. Two stages - build an Import file, review/correct it,
         then build the final Zoho-upload-ready file from it.
  TAB 5: Verification            — checks any of Tabs 1-4's own output
         against a manually-prepared reference file, and writes a
         report of what matched, what differs, what's missing, and
         what's extra.

Use Tab 1 if all you need is the raw Receipts data (e.g. to feed into
the Purchase Converter Tool's Tab 2 "GRN data" input). Use Tab 2 when
you want the fuller picture, ready to eyeball against Odoo before
anyone clicks "Create Bill" themselves. Use Tab 3 for the monthly
purchase reconciliation instead of building the Reconcile sheet by hand.
Use Tab 4 for preparing non-registered-vendor purchases for Zoho.
Use Tab 5 whenever you want to double-check Tabs 1-4 against work
someone did by hand.

Both tabs' output files are styled to match the finance team's own
"Daily GRN vs Invoice reconciliation.xlsx" Google Sheet — same fonts
(Calibri bold headers, Arial body text), same number/date formats, no
colour-coded highlighting (their sheet doesn't use any either — flags
show up as plain text in the "Needs Review" column instead).

Note: Invoice value, Vendor Bill Creation, and payment tracking are
NOT part of this report — confirmed directly with Yamuna (2026-08-29)
that these are handled as a separate, later process, not part of doc 1
at all.


HOW TO RUN IT
---------------
Double-click "Bhoomi_Purchase_Automation_Tool.exe" in this folder.
(No installation needed. If Windows shows a blue "Windows protected your
PC" warning the first time, click "More info" then "Run anyway" — this
only happens once, the first time you run it.)

FIRST TIME ONLY: the app opens on the "Setup" tab automatically if no API
key has been saved on this computer yet. Paste in the Odoo API key (see
"GETTING AN API KEY" below if you don't have one) and click Save — that's
it, no PowerShell, no environment variables, nothing else to configure.
You won't need to do this again on this computer.

After that (or every time after the first), click "Test Connection" at
the top of the window — it should say something like "Connected OK"
within a few seconds. If it says the connection failed, see IF SOMETHING
GOES WRONG below.


GETTING AN API KEY (if you don't already have one)
--------------------------------------------------------
1. Log into Odoo, click your profile icon (top right) → Preferences.
2. Click the "Account Security" tab.
3. Under "API Keys," click to create a new one, give it a description
   (e.g. "Bhoomi Purchase Automation Tool"), and copy the key shown.
   IMPORTANT: Odoo only shows you this value ONCE, right when you create
   it — if you close that popup without copying it, you'll need to
   delete that key and make a new one. Paste it straight into the Setup
   tab before doing anything else.


SETTING UP A NEW COMPUTER
--------------------------------------------------------
Odoo and Zoho are set up completely differently on purpose - Odoo is
quick enough that everyone does it themselves; Zoho's setup is a real
OAuth flow (Self Client, Grant Token, etc.) that isn't something to ask
the finance team to do. They're stored in two SEPARATE files for
exactly this reason - copying one can never accidentally overwrite the
other.

ODOO — everyone does this themselves, individually
Each person gets their own Odoo API key and enters it themselves, the
same "GETTING AN API KEY" steps as above (log into Odoo → Preferences →
Account Security → API Keys → create one → paste into the Setup tab →
Save). Nothing to copy from another computer - every person's key is
their own.

ZOHO — set up once, then copied to every other computer
Nobody but whoever administers this tool should go through the Zoho
OAuth setup (see "CONNECTING ZOHO" below). Once it's done on one
computer, copy this ONE file to give every other computer the same
connection, with nobody there needing to do anything at all:

    Source (on the admin's computer):
        %APPDATA%\BhoomiGRNTool\zoho_config.json

    Destination (on the new computer, same relative path):
        %APPDATA%\BhoomiGRNTool\zoho_config.json
        (create the BhoomiGRNTool folder there first if it doesn't exist)

Easiest way if both computers are on the same network - open PowerShell
on the admin's computer and run (replace COMPUTERNAME with the other
machine's name, or a mapped drive letter if you have one):

    New-Item -ItemType Directory -Force "\\COMPUTERNAME\C$\Users\<their-username>\AppData\Roaming\BhoomiGRNTool"
    Copy-Item "$env:APPDATA\BhoomiGRNTool\zoho_config.json" "\\COMPUTERNAME\C$\Users\<their-username>\AppData\Roaming\BhoomiGRNTool\"

If the computers aren't networked (a plain USB drive is the most common
case), just copy zoho_config.json onto the USB drive, then onto the new
computer at the destination path above - Windows Explorer's normal
copy-paste works fine, no command needed.

Either way, this file holds a live credential (like a password) - use a
transfer method you control (USB drive, or a direct network copy like
above) rather than emailing it or dropping it in a synced cloud folder.


WHERE OUTPUT FILES GO
--------------------------
By default, every tab saves its output next to this program, inside a
dated subfolder created automatically for each run - e.g.
"Automation_Outputs_Run_2026-08-07_to_2026-08-20". Running the same
date range again reuses that same folder and overwrites its own
earlier file, same as before this folder structure existed.

To save outputs somewhere else instead (e.g. a shared drive), go to the
Setup tab's "Output Folder" section and click "Browse..." to pick a
different base folder — the dated subfolders still get created inside
whichever folder you choose. Click "Reset to default" to go back to
saving next to the program.

Two exceptions: Tab 4's Stage 2 (Zoho Upload file) is always saved next
to whichever Import file it was built from, not a new dated folder, so
the two stay together regardless of where the Import file came from.
Tab 5 (Verification) has no date range of its own, so its dated folder
is named after today's date instead of a range.


TAB 1: PULL GRN DATA
=======================
1. Type a From date and To date, format YYYY-MM-DD (example: 2026-07-01).
   This is doc 1's own "Date of Transfer" filter — the same thing you'd
   type into Odoo's own date picker by hand.
2. Click "Pull GRN Data".
3. A file opens automatically when it's done, named like:
       "GRN 2026-07-01 to 2026-07-14.xlsx"
   saved in this same folder — ready to use as Tab 2's GRN data input in
   the Purchase Converter Tool.

VALIDATED against a real manual export (July 1-14 2026): the API pull's
1,500 rows are an EXACT match, row for row, against the manually
exported file's 1,500 real receipts — not just a matching count, the
identical set of Reference numbers.


TAB 2: GRN REVIEW REPORT
============================
1. Same From/To date entry as Tab 1.
2. Click "Build Review Report".
3. A file opens automatically, named like:
       "GRN Review Report 2026-07-01 to 2026-07-14.xlsx"

Columns A–G match the finance team's own "Daily GRN vs Invoice
reconciliation.xlsx" Google Sheet exactly — same names, same order — for
the part of it that's actually doc 1's own workflow (Date of Transfer,
Reference, Source Document, Contact, Category, PO value, GRN Value).
Category is left genuinely BLANK — not guessed — because we haven't yet
confirmed how to compute it from Odoo data. Columns after G are this
tool's own extra diagnostics (Receipt Count, whether a receipt was
cancelled, Odoo's own invoice status, the difference between GRN and PO
value, and a "Needs Review" column explaining what's worth checking).

Invoice value, Vendor Bill Creation, and payment tracking are NOT
included — confirmed with Yamuna these belong to a separate, later
process, not doc 1.

VALIDATED against the same real sheet: 96.8%+ exact match on GRN Value
after several real bugs were found and fixed during testing — see
NOTES_technical.md for the full history.


TAB 3: PURCHASE RECONCILIATION
============================
1. Same From/To date entry as the other tabs.
2. GST gets filled in one of two ways:
     - If Zoho is connected (see the Setup tab's "Zoho API" section
       below), GST is pulled live automatically — nothing to do here.
     - Otherwise, click "Browse..." and select your latest Zoho vendor
       export (Display Name / GSTIN columns). Leave it blank to skip
       GST entirely — it will just be left empty, never guessed.
3. Click "Build Reconciliation".
4. A file opens automatically, named like:
       "Purchase Reconciliation 2026-08-01 to 2026-08-14.xlsx"

Columns match the team's own real "Reconcile" sheet exactly — same
names, same order, one row per PO line (not one row per PO). A few
columns are deliberately left BLANK for someone to fill in by hand,
never guessed: Reasons For T Qty, Vendor Inv No./Inv. Date/Qty/Price/
Amt, and Remarks — these are meant as a check against the *real* vendor
bill, not a repeat of what Odoo already has on file, so auto-filling
them would remove the whole point of the check. The "Diff. of Vendor
Bill Amt & Inv. Val" column is a live formula, so it fills itself in
automatically the moment you type in the Amt column.

This tab does not chase "missing POs" the way the manual doc 2 process
does — that whole step only exists to work around a partial manual
export, and pulling live from Odoo for the full date range doesn't have
that gap in the first place.

VALIDATED against real Odoo data: a full August 2026 run completed with
no errors, and both fields that were flagged as unconfirmed assumptions
when this tab was first built (Date, Product Category) came back
correct. A later comparison against the team's own real Reconcile
workbook caught a real scoping bug (this tab was including POs by
Receipt date instead of the PO's own order date, pulling in old
unrelated POs and missing some genuinely-in-range ones) — fixed; see
NOTES_technical.md for the full before/after evidence.


TAB 4: PURCHASE IMPORT
============================
Doc 3 - "GRN Consolidation & Zoho Upload Workflow" - for the
non-registered vendors carved out of doc 2's reconciliation. Two
separate stages, run one after the other:

STAGE 1 - Build Import File
1. Same From/To date entry as Tab 3.
2. Optional: click "Browse..." and select your team's real conversion
   file (e.g. "Conversion & Vendor final.xlsx") if any of your SKUs are
   tracked in a different unit in Odoo vs Zoho (e.g. pieces vs kg).
   Works with either the SKU/Zoho/Odoo shape or the older SKU/UOM/Zoho/
   Odoo shape - located by column headers, not a fixed file layout.
   A "Registered Vendors" sheet some versions of this file carry is
   never used - which vendor is registered always comes live from Zoho,
   not from a lookup sheet. Leave the file blank to skip conversion
   entirely - Quantity/Price are left as Odoo has them for any SKU not
   found in the file, never guessed.
3. Click "Build Import File". A file opens automatically, named like:
       "Purchase Import 2026-08-01 to 2026-08-14.xlsx"

This file is meant to be REVIEWED, not used as-is. Two things are
deliberately left for a person to check:
  - "Vendor (Zoho)" / "Vendor Match Status" — if Zoho has no exact match
    for the vendor's Odoo name, the Zoho column is left blank and
    flagged "Needs manual correction" — find and type in the correct
    Zoho name yourself, the same way doc 3's own instructions describe.
  - "SKU Code" is read directly from Odoo's own product naming, not
    cross-checked against Zoho's own item list (no live connection to
    that yet) — double-check these before moving to Stage 2 if you're
    not sure they line up.

STAGE 2 - Build Zoho Upload File
1. Point "Import file" at the file from Stage 1 (already filled in
   automatically after Stage 1 runs) — after you've made any manual
   corrections above and saved it.
2. Click "Build Zoho Upload File". A file named "Zoho Upload.xlsx"
   opens automatically.

This does the rounding doc 3 describes (Zoho doesn't accept decimal
quantities) and works out the value Adjustment needed per PO so the
books still add up to the real invoiced total. This file is the FINAL
output — this tool does NOT upload it into Zoho for you. Review it,
then upload it yourself through Zoho's own import screen, the same way
doc 1's Bill creation and doc 2's manual columns were never automated
either — a real write into your live financial records always stays a
human decision.


TAB 5: VERIFICATION
============================
Checks any of Tabs 1-4's own output against a file someone prepared by
hand, and writes a "Verification Report" showing what matched, what
differs (both values side by side, plus the difference), what's in the
manual file but missing from ours, and what's in ours but not the
manual file.

1. Choose which report you're checking from the dropdown: Pull GRN
   Data / GRN Review Report / Purchase Reconciliation / Purchase Import
   - Import File (Stage 1) / Purchase Import - Zoho Upload File
   (Stage 2). Tab 4 makes two different files, so it gets two separate
   modes here - pick the one matching the file you actually built.
2. Browse to the automation's own output file.
3. Browse to the manually-prepared reference file for the same thing.
4. Click "Run Verification". A "Verification Report - <mode>.xlsx" file
   opens automatically.

The column headers in your manual reference file don't need to match
our own output's headers exactly - "SKU Code" is recognised as the
same thing as "SKU", for example. An exact match is always preferred;
a close-but-not-identical header is only accepted when there's no
ambiguity about which column was meant (if a wanted column's name could
match more than one real column, it's treated as not found rather than
guessed).

If the manual reference file has several sheets that could all be the
right one (e.g. a workbook with a separate tab per month, all using the
same column headers), you'll get a clear message listing every sheet it
found ambiguous, asking you to rename the one you want or hide/delete
the others, rather than silently guessing and producing a
confidently-wrong report.

Numbers are compared with the same +-1 tolerance used everywhere else
in this project — a difference smaller than that is treated as a
rounding difference, not a real mismatch.

For a meaningful comparison, run the automation for a date range that
actually overlaps the manual reference file's own data — if the
automation was run for "today" but the reference file only covers an
earlier period, most rows will show as "extra in ours" simply because
they don't exist yet in the older file, not because anything is wrong.


CONNECTING ZOHO (OPTIONAL, FOR LIVE GST LOOKUP — ONE-TIME TECHNICAL SETUP)
================================================================
This is a one-time step for whoever sets up this tool — NOT something
the finance team ever needs to do or even know about. Without it, Tab 3
still works fine — GST is just left to a manual "Browse..." file each
time (see Tab 3 above) instead of pulling live.

1. In Zoho's API Console (api-console.zoho.in), create a "Self Client"
   — this is the right option for an unattended background tool like
   this one, not the browser-redirect options.
2. Under "Generate Code", set Scope to ZohoBooks.contacts.READ (or
   broader), pick a short expiry, and click Create — this gives you a
   short-lived, single-use Grant Token.
3. Immediately run, from a terminal in this folder:
       python3 zoho_get_refresh_token.py
   It prompts for Client ID, Client Secret, and the Grant Token, then
   does everything else itself — validates the connection and saves it
   directly into this tool's own config. Nothing to copy-paste into the
   app afterward, and nobody needs to open the Setup tab's Zoho section
   at all.

That's it — Tab 3 will pull GST live from Zoho from then on, on that
computer, with no further action from anyone. The Setup tab's Zoho
section only ever shows connection status (and a "Clear saved
connection" button) — there's no way to paste credentials into the app
itself, on purpose, so there's only one path to set this up and no
confusion about which one to use.

Setting this up on a second computer: either re-run the script there,
or see "SETTING UP A NEW COMPUTER" near the top of this file - copying
one file (zoho_config.json, separate from the Odoo key) sets up Zoho
there with nothing else to do.

If the Grant Token exchange fails, it's almost always because the code
was already used once or too much time passed since generating it —
just generate a fresh one and try again right away. See
NOTES_technical.md for the specific errors encountered while setting
this up the first time and what each one meant.


WHAT THIS TOOL DOES NOT DO (ON PURPOSE)
--------------------------------------------
This is READ-ONLY everywhere. It only ever asks Odoo for data — it never
creates, edits, or deletes anything. Specifically, it does NOT automate:
  - Doc 1 step 8 (creating the actual Bill in Odoo) — a real write into
    your live financial records. That stays fully manual, and building
    automation for it needs its own separate, deliberate decision — not
    something bundled quietly into a read-only reporting tool.
  - Doc 1 step 5 (updating the Daily GRN Google Sheet) — this tool has
    no Google Sheets access at all. You still copy/compare manually.
  - Anything about Category, Vendor Bill Creation, or payment tracking —
    left blank rather than guessed, since we haven't confirmed the
    right logic for these yet.


IF SOMETHING GOES WRONG
----------------------------
The tool shows a plain-English error message rather than crashing. Most
issues come down to the Odoo API key:
  - "No Odoo API key has been set up yet" — go to the Setup tab, paste
    the key in, click Save.
  - "Login to Odoo failed" — the saved key may have been deleted or
    expired in Odoo's own Account Security settings. Go back to Odoo,
    make a new API key, then re-enter it on the Setup tab.

If you ever need to move to a DIFFERENT computer, the saved key doesn't
travel with the project folder — the Setup step needs doing once on each
new computer this tool runs on.

A file called "grn_tool_error_log.txt" will appear in this folder with
technical details for anything else — send that along if you get stuck.

If a row count or value looks suspicious, the same kind of check used to
validate this tool originally (comparing exact rows between our output
and the real "Daily GRN vs Invoice reconciliation.xlsx" sheet, not just
totals) is the right way to investigate — see NOTES_technical.md for the
full history of what was checked and fixed along the way.
