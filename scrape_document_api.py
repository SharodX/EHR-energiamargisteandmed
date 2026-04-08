#!/usr/bin/env python3
"""
EHR Document API Scraper - New dotyID energy carrier data
=========================================================
Scrapes carrier-level energy data for new-form energy certificates (dotyID 11583/11584)
via the EHR Document API with OAuth2/TARA authentication.

Usage:
    # Test with 10 certificates
    python3 scrape_document_api.py --test 10

    # Full scrape (all new dotyID certs)
    python3 scrape_document_api.py

    # Resume interrupted scrape
    python3 scrape_document_api.py --resume

    # Custom rate limit
    python3 scrape_document_api.py --delay 0.5

    # Dry run - list certs to scrape without fetching
    python3 scrape_document_api.py --dry-run

Auth:
    On first run (or when session expires), the script opens a browser for TARA login.
    Subsequent token refreshes are automatic. Refresh tokens are saved to disk for resume.

Output:
    scrape_output/metadata/          - raw JSON per certificate (step 1)
    scrape_output/energiaandmed/     - raw JSON per certificate (step 2)
    scrape_output/carrier_data.csv   - combined flat CSV of all carrier data
    scrape_output/progress.json      - progress tracker for resume
    scrape_output/errors.json        - failed certificates for retry
"""

import argparse
import csv
import json
import os
import sys
import time
import webbrowser
import urllib.parse
from datetime import datetime
from http.server import HTTPServer, BaseHTTPRequestHandler
from pathlib import Path
from threading import Thread

import openpyxl
import requests

# --- Configuration ---

KEYCLOAK_REALM = "https://livekluster.ehr.ee/auth/realms/eehitus"
AUTH_URL = f"{KEYCLOAK_REALM}/protocol/openid-connect/auth"
TOKEN_URL = f"{KEYCLOAK_REALM}/protocol/openid-connect/token"
CLIENT_ID = "portal"
CALLBACK_URL = "https://oauth.pstmn.io/v1/callback"  # Postman callback (registered in Keycloak)
SCOPE = "openid profile email portal"

DOCUMENT_API = "https://livekluster.ehr.ee/api/document/v1"
BASE_DIR = Path(__file__).parent
OUTPUT_DIR = BASE_DIR / "scrape_output"
XLSX_PATH = BASE_DIR / "Ehitise energiaklassi andmed.xlsx"
TOKEN_FILE = OUTPUT_DIR / "tokens.json"
PROGRESS_FILE = OUTPUT_DIR / "progress.json"
ERRORS_FILE = OUTPUT_DIR / "errors.json"
CSV_FILE = OUTPUT_DIR / "carrier_data.csv"

NEW_DOTY_IDS = {11583, 11584}
DEFAULT_DELAY = 1.0  # seconds between API calls
REFRESH_MARGIN = 120  # refresh token 2 min before expiry


# --- Auth ---

class CallbackHandler(BaseHTTPRequestHandler):
    """Captures the OAuth2 authorization code from browser redirect."""
    auth_code = None

    def do_GET(self):
        query = urllib.parse.urlparse(self.path).query
        params = urllib.parse.parse_qs(query)
        if "code" in params:
            CallbackHandler.auth_code = params["code"][0]
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.end_headers()
            self.wfile.write(b"<h2>Login successful! You can close this tab.</h2>")
        else:
            self.send_response(400)
            self.end_headers()
            self.wfile.write(b"No auth code received")

    def log_message(self, format, *args):
        pass  # suppress logs


def login_via_refresh_token():
    """Prompts user to paste a refresh token from Postman."""
    print("\n--- Authentication ---")
    print("Get a token from Postman (OAuth2 tab -> Get New Access Token),")
    print("then paste the refresh_token value below.\n")
    refresh_token = input("Refresh token: ").strip()
    if not refresh_token:
        print("No token provided, exiting.")
        sys.exit(1)

    # Exchange refresh token for fresh token pair
    resp = requests.post(TOKEN_URL, data={
        "grant_type": "refresh_token",
        "client_id": CLIENT_ID,
        "refresh_token": refresh_token,
    })
    if resp.status_code != 200:
        print(f"Token exchange failed ({resp.status_code}): {resp.text}")
        sys.exit(1)

    tokens = resp.json()
    tokens["obtained_at"] = time.time()
    print("Authentication successful!\n")
    return tokens


class TokenManager:
    """Manages OAuth2 tokens with automatic refresh."""

    def __init__(self):
        self.tokens = None
        self.load_tokens()

    def load_tokens(self):
        if TOKEN_FILE.exists():
            with open(TOKEN_FILE) as f:
                self.tokens = json.load(f)
            # Check if refresh token is still valid
            elapsed = time.time() - self.tokens.get("obtained_at", 0)
            refresh_expires = self.tokens.get("refresh_expires_in", 1800)
            if elapsed > refresh_expires - 30:
                print("Saved refresh token expired, need fresh login.")
                self.tokens = None

    def save_tokens(self):
        OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        with open(TOKEN_FILE, "w") as f:
            json.dump(self.tokens, f, indent=2)

    def ensure_authenticated(self):
        if self.tokens is None:
            self.tokens = login_via_refresh_token()
            self.save_tokens()

    def get_access_token(self):
        self.ensure_authenticated()

        # Check if access token needs refresh
        elapsed = time.time() - self.tokens.get("obtained_at", 0)
        expires_in = self.tokens.get("expires_in", 900)
        if elapsed > expires_in - REFRESH_MARGIN:
            self._refresh()

        return self.tokens["access_token"]

    def _refresh(self):
        refresh_token = self.tokens.get("refresh_token")
        if not refresh_token:
            print("No refresh token, need fresh login.")
            self.tokens = login_via_refresh_token()
            self.save_tokens()
            return

        try:
            resp = requests.post(TOKEN_URL, data={
                "grant_type": "refresh_token",
                "client_id": CLIENT_ID,
                "refresh_token": refresh_token,
            })
            if resp.status_code == 200:
                self.tokens = resp.json()
                self.tokens["obtained_at"] = time.time()
                self.save_tokens()
            else:
                print(f"Refresh failed ({resp.status_code}), need fresh login.")
                self.tokens = login_via_refresh_token()
                self.save_tokens()
        except Exception as e:
            print(f"Refresh error: {e}, need fresh login.")
            self.tokens = login_via_refresh_token()
            self.save_tokens()

    def headers(self):
        return {"Authorization": f"Bearer {self.get_access_token()}"}


# --- Data Loading ---

def load_new_doty_certs():
    """Load all new dotyID dok_nr values from XLSX."""
    print(f"Loading certificates from {XLSX_PATH.name}...")
    wb = openpyxl.load_workbook(str(XLSX_PATH), read_only=True)
    ws = wb.active
    headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
    dok_idx = headers.index("dok_nr")
    ehr_idx = headers.index("ehr_kood")

    certs = {}  # dok_nr -> ehr_kood (dedup)
    for row in ws.iter_rows(min_row=2, values_only=True):
        dok = str(row[dok_idx] or "").strip()
        ehr = str(row[ehr_idx] or "").strip()
        if not dok:
            continue
        parts = dok.split("/")
        if len(parts) != 2 or len(parts[0]) < 7:
            continue
        try:
            doty = int(parts[0][2:7])
        except ValueError:
            continue
        if doty in NEW_DOTY_IDS and dok not in certs:
            certs[dok] = ehr

    wb.close()
    print(f"  Found {len(certs)} unique new dotyID certificates")
    return certs


# --- Progress Tracking ---

def load_progress():
    if PROGRESS_FILE.exists():
        with open(PROGRESS_FILE) as f:
            return json.load(f)
    return {"completed": [], "started_at": None, "last_updated": None}


def save_progress(progress):
    progress["last_updated"] = datetime.now().isoformat()
    with open(PROGRESS_FILE, "w") as f:
        json.dump(progress, f, indent=2)


def load_errors():
    if ERRORS_FILE.exists():
        with open(ERRORS_FILE) as f:
            return json.load(f)
    return []


def save_errors(errors):
    with open(ERRORS_FILE, "w") as f:
        json.dump(errors, f, indent=2)


# --- Scraping ---

def parse_dok_nr(dok_nr):
    """Split dok_nr '2511584/00025' into prefix '2511584' and suffix '00025'."""
    parts = dok_nr.split("/")
    return parts[0], parts[1]


def fetch_metadata(session, token_mgr, dok_nr):
    """Step 1: Fetch certificate metadata."""
    prefix, suffix = parse_dok_nr(dok_nr)
    url = f"{DOCUMENT_API}/document/kek/{prefix}/{suffix}"
    resp = session.get(url, headers=token_mgr.headers())
    resp.raise_for_status()
    return resp.json()


def fetch_energiaandmed(session, token_mgr, dok_nr, en_margis_id):
    """Step 2: Fetch carrier-level energy data."""
    prefix, suffix = parse_dok_nr(dok_nr)
    url = f"{DOCUMENT_API}/document/{prefix}/{suffix}/kek/{en_margis_id}/energiaandmed"
    resp = session.get(url, headers=token_mgr.headers())
    resp.raise_for_status()
    return resp.json()


def flatten_carrier_data(dok_nr, ehr_kood, metadata, energiaandmed):
    """Flatten energy carrier data into CSV rows."""
    rows = []
    for system in energiaandmed:
        liik = system.get("liik", "")
        # Get unique techno system info (deduplicated - all entries share same carrier info)
        tech = system.get("technoSystems", [])
        if tech:
            t = tech[0]
            allikas_kood = t.get("allikasKood", "")
            allikas_txt = t.get("allikasTxt", "")
            kandja_kood = t.get("energiakandjaKood", "")
            kandja_txt = t.get("energiakandjaTxt", "")
            kandja_yhik = t.get("energiakandjaYhik", "")
            tech_id = t.get("id", "")
            n_ehos = len(tech)  # number of building parts using this system
        else:
            allikas_kood = allikas_txt = kandja_kood = kandja_txt = kandja_yhik = ""
            tech_id = ""
            n_ehos = 0

        for aasta_key in ["aasta1", "aasta2", "aasta3"]:
            aasta_data = system.get(aasta_key)
            if aasta_data is None:
                continue
            rows.append({
                "ehr_kood": ehr_kood,
                "dok_nr": dok_nr,
                "etaKekType": metadata.get("etaKekType", ""),
                "etaKekVal": metadata.get("etaKekVal", ""),
                "energiaKlass": metadata.get("energiaKlassTxt", ""),
                "hooneKategooria": metadata.get("hooneKategooriaTxt", ""),
                "rekoAasta": metadata.get("rekoAasta", ""),
                "periood": metadata.get("periood", ""),
                "liik": liik,
                "techSystemId": tech_id,
                "allikasKood": allikas_kood,
                "allikasTxt": allikas_txt,
                "energiakandjaKood": kandja_kood,
                "energiakandjaTxt": kandja_txt,
                "energiakandjaYhik": kandja_yhik,
                "n_ehos": n_ehos,
                "aasta": aasta_data.get("aasta", ""),
                "tarbitudKogus": aasta_data.get("tarbitudKogus", ""),
                "tarbitudErikasutus": aasta_data.get("tarbitudErikasutus", ""),
                "exporditudKogus": aasta_data.get("exporditudKogus", ""),
                "exportEriKasutus": aasta_data.get("exportEriKasutus", ""),
                "toodetudKogus": aasta_data.get("toodetudKogus", ""),
                "toodetudErikasutus": aasta_data.get("toodetudErikasutus", ""),
            })
    return rows


CSV_FIELDS = [
    "ehr_kood", "dok_nr", "etaKekType", "etaKekVal", "energiaKlass",
    "hooneKategooria", "rekoAasta", "periood",
    "liik", "techSystemId", "allikasKood", "allikasTxt",
    "energiakandjaKood", "energiakandjaTxt", "energiakandjaYhik", "n_ehos",
    "aasta", "tarbitudKogus", "tarbitudErikasutus",
    "exporditudKogus", "exportEriKasutus",
    "toodetudKogus", "toodetudErikasutus",
]


def init_csv():
    """Initialize CSV file with headers if it doesn't exist or is empty."""
    if not CSV_FILE.exists() or CSV_FILE.stat().st_size == 0:
        with open(CSV_FILE, "w", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(f, fieldnames=CSV_FIELDS)
            writer.writeheader()


def append_csv(rows):
    """Append rows to CSV."""
    with open(CSV_FILE, "a", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=CSV_FIELDS)
        writer.writerows(rows)


# --- Main ---

def scrape(certs, token_mgr, delay=DEFAULT_DELAY, resume=False, test_limit=None):
    """Main scrape loop."""
    # Setup output dirs
    (OUTPUT_DIR / "metadata").mkdir(parents=True, exist_ok=True)
    (OUTPUT_DIR / "energiaandmed").mkdir(parents=True, exist_ok=True)

    # Load progress
    progress = load_progress() if resume else {"completed": [], "started_at": None, "last_updated": None}
    errors = load_errors() if resume else []
    completed_set = set(progress["completed"])

    if progress["started_at"] is None:
        progress["started_at"] = datetime.now().isoformat()

    init_csv()

    # Filter out already completed
    todo = [(dok, ehr) for dok, ehr in certs.items() if dok not in completed_set]
    if test_limit:
        todo = todo[:test_limit]

    total = len(todo)
    already_done = len(completed_set)
    if already_done > 0 and resume:
        print(f"Resuming: {already_done} already completed, {total} remaining")
    print(f"Scraping {total} certificates (delay: {delay}s per request)\n")

    session = requests.Session()
    session.headers.update({"Accept": "*/*,application/json"})

    ok = 0
    fail = 0
    t0 = time.time()

    for i, (dok_nr, ehr_kood) in enumerate(todo, 1):
        prefix, suffix = parse_dok_nr(dok_nr)
        label = f"[{i}/{total}] {dok_nr} (EHR {ehr_kood})"

        try:
            # Step 1: metadata
            metadata = fetch_metadata(session, token_mgr, dok_nr)
            en_margis_id = metadata.get("enMargisId")

            # Save raw metadata
            meta_file = OUTPUT_DIR / "metadata" / f"{prefix}_{suffix}.json"
            with open(meta_file, "w", encoding="utf-8") as f:
                json.dump(metadata, f, ensure_ascii=False, indent=2)

            # Step 2: energiaandmed
            if en_margis_id:
                ea_data = fetch_energiaandmed(session, token_mgr, dok_nr, en_margis_id)

                # Save raw energiaandmed
                ea_file = OUTPUT_DIR / "energiaandmed" / f"{prefix}_{suffix}.json"
                with open(ea_file, "w", encoding="utf-8") as f:
                    json.dump(ea_data, f, ensure_ascii=False, indent=2)

                # Flatten and append to CSV
                rows = flatten_carrier_data(dok_nr, ehr_kood, metadata, ea_data)
                if rows:
                    append_csv(rows)

                n_systems = len(ea_data)
                n_rows = len(rows)
                print(f"  {label} - OK (KEK {metadata.get('etaKekVal')}, "
                      f"class {metadata.get('energiaKlassTxt')}, "
                      f"{n_systems} systems, {n_rows} CSV rows)")
            else:
                print(f"  {label} - OK (no enMargisId, metadata only)")

            ok += 1
            progress["completed"].append(dok_nr)

            time.sleep(delay)

        except requests.exceptions.HTTPError as e:
            status = e.response.status_code if e.response is not None else "?"
            print(f"  {label} - FAIL (HTTP {status})")
            errors.append({"dok_nr": dok_nr, "ehr_kood": ehr_kood, "error": str(e), "status": status, "time": datetime.now().isoformat()})
            fail += 1
            # 404 = cert doesn't exist, skip permanently; other errors = retry later
            if status in (404, 403, 410):
                progress["completed"].append(dok_nr)
            time.sleep(delay * 2)  # back off on errors

        except Exception as e:
            print(f"  {label} - FAIL ({e})")
            errors.append({"dok_nr": dok_nr, "ehr_kood": ehr_kood, "error": str(e), "time": datetime.now().isoformat()})
            fail += 1
            time.sleep(delay * 2)

        # Save progress every 10 certs
        if i % 10 == 0:
            save_progress(progress)
            save_errors(errors)

    # Final save
    save_progress(progress)
    save_errors(errors)

    elapsed = time.time() - t0
    print(f"\n--- Done ---")
    print(f"  OK: {ok}, Failed: {fail}, Time: {elapsed:.0f}s")
    print(f"  CSV: {CSV_FILE}")
    print(f"  Raw JSON: {OUTPUT_DIR / 'metadata/'}, {OUTPUT_DIR / 'energiaandmed/'}")
    if errors:
        print(f"  Errors: {ERRORS_FILE} ({len(errors)} entries)")


def main():
    parser = argparse.ArgumentParser(description="EHR Document API scraper for new dotyID carrier data")
    parser.add_argument("--test", type=int, metavar="N", help="Only scrape N certificates (test mode)")
    parser.add_argument("--resume", action="store_true", help="Resume from last progress checkpoint")
    parser.add_argument("--delay", type=float, default=DEFAULT_DELAY, help=f"Delay between requests in seconds (default: {DEFAULT_DELAY})")
    parser.add_argument("--dry-run", action="store_true", help="List certificates to scrape without fetching")
    args = parser.parse_args()

    # Load certificates
    certs = load_new_doty_certs()
    if not certs:
        print("No new dotyID certificates found in XLSX.")
        sys.exit(1)

    if args.dry_run:
        todo = list(certs.items())
        if args.test:
            todo = todo[:args.test]
        print(f"\nWould scrape {len(todo)} certificates:")
        for dok, ehr in todo[:20]:
            print(f"  {dok} (EHR {ehr})")
        if len(todo) > 20:
            print(f"  ... and {len(todo) - 20} more")
        return

    # Auth
    token_mgr = TokenManager()
    token_mgr.ensure_authenticated()

    # Scrape
    scrape(certs, token_mgr, delay=args.delay, resume=args.resume, test_limit=args.test)


if __name__ == "__main__":
    main()
