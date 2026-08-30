"""
One-time (or once-per-machine) setup helper: exchanges a Zoho "Self
Client" Grant Token for a Refresh Token, then saves it directly into the
GRN Tool's own config file - the same file/format the Setup tab's
"Connect" button writes to. Run this locally - it never sends anything
to Claude or anywhere except Zoho's own API.

This is a developer/setup step, not something the finance team ever
needs to run or even know exists. Once this succeeds, Tab 3 pulls GST
from Zoho automatically forever after (until the Client Secret is
rotated or the connection is revoked) - nobody needs to open the Setup
tab's Zoho section or paste anything into the GUI.

The Grant Token from the API Console's "Generate Code" screen is
short-lived (a few minutes) and single-use - run this script right
after generating it, not later, and generate a fresh one for every
attempt (a token already tried once, successfully or not, is dead).

Usage:
    python3 zoho_get_refresh_token.py

You'll be prompted for:
  - Client ID       (from the Self Client screen)
  - Client Secret    (typed hidden, not echoed to the screen)
  - Grant Token       (the code from "Generate Code")
  - Accounts domain  (accounts.zoho.in for an India account - confirmed
                       correct for Bhoomi's org on 2026-08-29)
"""

import getpass
import json
import urllib.error
import urllib.parse
import urllib.request

import zoho_core as zc


def main():
    print("Zoho Self Client - Grant Token to Refresh Token exchange")
    print("=" * 60)
    client_id = input("Client ID: ").strip()
    client_secret = getpass.getpass("Client Secret (hidden): ").strip()
    grant_token = input("Grant Token (from 'Generate Code'): ").strip()
    domain = input("Accounts domain [accounts.zoho.in]: ").strip() or "accounts.zoho.in"

    url = f"https://{domain}/oauth/v2/token"
    data = urllib.parse.urlencode({
        "grant_type": "authorization_code",
        "client_id": client_id,
        "client_secret": client_secret,
        "code": grant_token,
    }).encode("utf-8")

    req = urllib.request.Request(url, data=data, method="POST")
    try:
        with urllib.request.urlopen(req, timeout=15) as resp:
            body = json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        print("\nRequest failed:")
        print(e.read().decode("utf-8"))
        print(
            "\nMost common cause: the Grant Token already expired (they're "
            "only valid a few minutes) or was already used once. Generate "
            "a fresh one from the 'Generate Code' screen and re-run this "
            "script immediately."
        )
        return

    if "refresh_token" not in body:
        print("\nNo refresh_token in the response - full response was:")
        print(json.dumps(body, indent=2))
        return

    refresh_token = body["refresh_token"]

    print("\nGot the Refresh Token. Validating it and saving it into the GRN Tool's own config now ...")
    try:
        org_id, org_name = zc.connect_and_save(client_id, client_secret, refresh_token, domain)
    except zc.ZohoConnectionError as e:
        print(f"\nSaved the exchange, but validation failed:\n{e}")
        print(
            "\nThe Refresh Token below is still valid, in case you want to "
            "enter it manually in the Setup tab instead:\n"
            f"  Refresh Token: {refresh_token}"
        )
        return

    print(f"\nDone. Saved and connected to: {org_name or org_id}")
    print(
        "\nNothing else to do - the GRN Tool (running on THIS computer) will "
        "now pull vendor GST live from Zoho automatically in Tab 3. No one "
        "needs to open the Setup tab's Zoho section unless this connection "
        "ever needs to be redone (e.g. after rotating the Client Secret)."
    )
    print(
        "\nTo set this up on a different computer: either re-run this whole "
        "script there, or copy this computer's "
        f"{zc.CONFIG_FILE} file to the same location on the other machine."
    )


if __name__ == "__main__":
    main()
