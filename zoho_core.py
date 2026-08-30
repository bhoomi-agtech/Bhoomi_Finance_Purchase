"""
Bhoomi GRN Tool — Zoho Books vendor/GSTIN lookup, doc 2 Phase 7.

Read-only (GET only — never creates/edits anything in Zoho). Live
replacement for reconciliation_core.load_gst_lookup(), which reads a
manually-downloaded export file. This module pulls the same information
directly from Zoho Books instead.

Every field name and endpoint below was confirmed against a real live
API response (2026-08-29), not assumed - see NOTES_technical.md for the
full raw JSON checked (vendor "A.R.Timbers", contact_id
277431000008356629):

    Organization ID     -> discovered automatically via GET
                            /books/v3/organizations (this account has
                            one: 60004288864, "Bhoomi India Agtech Pvt
                            Ltd") - never asked of the user directly, to
                            avoid a manual-entry transcription error for
                            a value the API can just tell us.
    Vendor display name -> contact_name (falls back to vendor_name, then
                            company_name, if blank - all three were
                            identical on the one real record checked;
                            kept as a fallback chain rather than assuming
                            that always holds)
    GSTIN                -> gst_no. Blank for an unregistered vendor -
                            treated the same as a missing lookup, never
                            fabricated.
    Vendor filter         -> contact_type=vendor query parameter
                            (confirmed live - returns only vendor
                            contacts, not customers)

Auth: OAuth2 refresh-token flow (Zoho "Self Client"). The stored refresh
token + client_id + client_secret are exchanged for a short-lived access
token on every call in this module - access tokens aren't cached between
runs since this tool only calls Zoho once per Reconciliation build, not
per-row, so the overhead of one extra request is negligible.

Credentials live in their OWN private per-user file,
%APPDATA%\\BhoomiGRNTool\\zoho_config.json - deliberately NOT the same
file grn_core.py's Odoo key uses, even though both live in the same
private folder for the same reason (never inside this shared project
folder, so it can't get swept up if the folder is zipped and shared).
Kept separate because Odoo and Zoho are set up completely differently
in practice: Odoo is per-person (each finance team member gets their
own API key via the Setup tab), Zoho is one-time-and-shared (set up
once via zoho_get_refresh_token.py, then this one file is copied to
every other computer as-is - too complex an OAuth flow for anyone else
to redo themselves). If they shared one file, copying it to set up Zoho
on a new machine would silently overwrite that person's own Odoo key.
"""

import json
import os
import urllib.error
import urllib.parse
import urllib.request

CONFIG_DIR = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), "BhoomiGRNTool")
# Deliberately its OWN file, separate from grn_core.py's config.json
# (which holds the Odoo key). Odoo is set up per-person, individually,
# via the Setup tab - each finance team member gets their own API key
# and types it in themselves. Zoho's OAuth setup is too complex for
# that (Self Client, Grant Token, etc.) - it's set up once by whoever
# administers this tool, then this ONE file is copied to every other
# computer as-is. If Zoho and Odoo shared one file, copying it to set
# up Zoho on a new machine would silently overwrite whatever Odoo key
# that person had already entered for themselves - a real conflict
# this split avoids entirely by construction, not by asking anyone to
# be careful.
CONFIG_FILE = os.path.join(CONFIG_DIR, "zoho_config.json")

PER_PAGE = 200
_CRED_KEYS = ["zoho_client_id", "zoho_client_secret", "zoho_refresh_token", "zoho_org_id", "zoho_domain"]


class ZohoConnectionError(Exception):
    """Message safe to show a non-technical user - never includes secrets."""


def _load_config():
    if not os.path.exists(CONFIG_FILE):
        return {}
    try:
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def _save_config(update):
    os.makedirs(CONFIG_DIR, exist_ok=True)
    data = _load_config()
    data.update(update)
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f)


def load_credentials():
    data = _load_config()
    if not all(data.get(k) for k in _CRED_KEYS[:4]):  # domain has a default, rest are required
        return None
    return {
        "client_id": data["zoho_client_id"],
        "client_secret": data["zoho_client_secret"],
        "refresh_token": data["zoho_refresh_token"],
        "org_id": data["zoho_org_id"],
        "org_name": data.get("zoho_org_name", ""),
        "domain": data.get("zoho_domain") or "accounts.zoho.in",
    }


def has_saved_credentials():
    return load_credentials() is not None


def clear_saved_credentials():
    data = _load_config()
    for k in _CRED_KEYS + ["zoho_org_name"]:
        data.pop(k, None)
    os.makedirs(CONFIG_DIR, exist_ok=True)
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f)


def _api_domain_for(accounts_domain):
    return "www.zohoapis.in" if accounts_domain.endswith(".in") else "www.zohoapis.com"


def _get_access_token(client_id, client_secret, refresh_token, domain):
    data = urllib.parse.urlencode({
        "grant_type": "refresh_token",
        "client_id": client_id,
        "client_secret": client_secret,
        "refresh_token": refresh_token,
    }).encode("utf-8")
    req = urllib.request.Request(f"https://{domain}/oauth/v2/token", data=data, method="POST")
    try:
        with urllib.request.urlopen(req, timeout=15) as resp:
            body = json.loads(resp.read().decode("utf-8"))
    except urllib.error.URLError as e:
        raise ZohoConnectionError(f"Could not reach Zoho:\n\n{e}")
    if "access_token" not in body:
        raise ZohoConnectionError(
            "Zoho login failed - the saved credentials may have been revoked.\n\n"
            "Go to the Setup tab and reconnect Zoho.\n\n"
            f"Zoho said: {body.get('error', body)}"
        )
    return body["access_token"]


def _zoho_get(url, access_token):
    req = urllib.request.Request(url, headers={"Authorization": f"Zoho-oauthtoken {access_token}"})
    try:
        with urllib.request.urlopen(req, timeout=30) as resp:
            return json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        raise ZohoConnectionError(f"Zoho API call failed:\n\n{e.read().decode('utf-8')}")
    except urllib.error.URLError as e:
        raise ZohoConnectionError(f"Could not reach Zoho:\n\n{e}")


def connect_and_save(client_id, client_secret, refresh_token, domain="accounts.zoho.in"):
    """Validates the credentials live (access token + organization list)
    before saving anything - never saves credentials that don't actually
    work. Returns (org_id, org_name) on success."""
    access_token = _get_access_token(client_id, client_secret, refresh_token, domain)
    api_domain = _api_domain_for(domain)
    body = _zoho_get(f"https://{api_domain}/books/v3/organizations", access_token)
    orgs = body.get("organizations", [])
    if not orgs:
        raise ZohoConnectionError("Connected to Zoho, but no organizations were returned for this account.")
    org_id = orgs[0]["organization_id"]
    org_name = orgs[0].get("name", "")
    _save_config({
        "zoho_client_id": client_id,
        "zoho_client_secret": client_secret,
        "zoho_refresh_token": refresh_token,
        "zoho_org_id": org_id,
        "zoho_org_name": org_name,
        "zoho_domain": domain,
    })
    return org_id, org_name


def test_connection():
    creds = load_credentials()
    if not creds:
        raise ZohoConnectionError("No Zoho credentials saved yet.\n\nGo to the Setup tab and connect Zoho.")
    access_token = _get_access_token(creds["client_id"], creds["client_secret"], creds["refresh_token"], creds["domain"])
    api_domain = _api_domain_for(creds["domain"])
    url = f"https://{api_domain}/books/v3/contacts?organization_id={creds['org_id']}&contact_type=vendor&per_page=1"
    body = _zoho_get(url, access_token)
    total = body.get("page_context", {}).get("total", "?")
    return f"Connected OK to {creds['org_name'] or creds['org_id']}. {total} vendor contact(s) visible."


def _fetch_all_vendor_contacts(log=print):
    """Shared pagination loop - every vendor contact's raw name/GSTIN
    fields, used by both fetch_gst_lookup() and fetch_vendor_names() so
    the paging logic (and its confirmed field names) only exists once."""
    creds = load_credentials()
    if not creds:
        raise ZohoConnectionError("No Zoho credentials saved yet.\n\nGo to the Setup tab and connect Zoho.")
    access_token = _get_access_token(creds["client_id"], creds["client_secret"], creds["refresh_token"], creds["domain"])
    api_domain = _api_domain_for(creds["domain"])

    contacts = []
    page = 1
    while True:
        url = (f"https://{api_domain}/books/v3/contacts"
               f"?organization_id={creds['org_id']}&contact_type=vendor"
               f"&per_page={PER_PAGE}&page={page}")
        body = _zoho_get(url, access_token)
        batch = body.get("contacts", [])
        contacts.extend(batch)
        log(f"  fetched page {page} ({len(batch)} vendor(s))")
        if not body.get("page_context", {}).get("has_more_page"):
            break
        page += 1
    return contacts


def fetch_gst_lookup(log=print):
    """Live equivalent of reconciliation_core.load_gst_lookup(). Returns
    {vendor name lowercased: gstin}, same shape as the file-based version
    so ReconciliationTab can use either interchangeably."""
    lookup = {}
    for c in _fetch_all_vendor_contacts(log=log):
        name = c.get("contact_name") or c.get("vendor_name") or c.get("company_name")
        gstin = c.get("gst_no")
        if name and gstin:
            lookup[name.strip().lower()] = gstin.strip()
    return lookup


def fetch_vendor_names(log=print):
    """Doc 3 Step 10 - the Zoho-side vendor name list, used to correct an
    Odoo vendor name that's spelled/labelled differently in Zoho. Returns
    a plain list of the real Zoho Display Names (not lowercased/keyed,
    since the caller needs the actual casing to write into the output,
    not just a lookup)."""
    names = []
    for c in _fetch_all_vendor_contacts(log=log):
        name = c.get("contact_name") or c.get("vendor_name") or c.get("company_name")
        if name:
            names.append(name.strip())
    return names
