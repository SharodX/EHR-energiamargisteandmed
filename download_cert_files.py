#!/usr/bin/env python3
"""
EHR Certificate File Downloader - Proof of Concept
====================================================
Downloads certificate PDFs and attachment files (lisad) from EHR Document API.

Three-step process per certificate:
  1. List files (public)  - GET /document/{prefix}/{suffix}/files
  2. Download cert PDF (public) - GET /pdf/document/nonpreview/{prefix}/{suffix}
  3. Download attachments (auth) - GET /file-upload-api/v1/file/{fileId}

Steps 1-2 require no authentication. Step 3 requires OAuth2/TARA bearer token.

Usage:
    # List files only (no auth needed)
    python3 download_cert_files.py --list-only 2411583/00052

    # Download cert PDF only (no auth needed)
    python3 download_cert_files.py --pdf-only 2411583/00052

    # Download everything including lisad (needs auth)
    python3 download_cert_files.py 2411583/00052 2411584/00450

    # Download from file with dok_nr list
    python3 download_cert_files.py --from-file dok_nrs.txt
"""

import argparse
import json
import os
import sys
import time
from pathlib import Path

import requests

# --- Configuration ---

DOCUMENT_API = "https://livekluster.ehr.ee/api/document/v1"
FILE_API = "https://livekluster.ehr.ee/api/file-upload-api/v1"
KEYCLOAK_REALM = "https://livekluster.ehr.ee/auth/realms/eehitus"
TOKEN_URL = f"{KEYCLOAK_REALM}/protocol/openid-connect/token"
CLIENT_ID = "portal"

OUTPUT_DIR = Path(__file__).parent / "downloaded_files"


# --- Auth (reuses carrier scraper pattern) ---

def get_token():
    """Prompt for refresh token from Postman, exchange for access token."""
    print("\n--- Authentication (needed for attachment downloads) ---")
    print("Get a token from Postman (OAuth2 tab -> Get New Access Token),")
    print("then paste the refresh_token value below.\n")
    refresh_token = input("Refresh token: ").strip()
    if not refresh_token:
        return None

    resp = requests.post(TOKEN_URL, data={
        "grant_type": "refresh_token",
        "client_id": CLIENT_ID,
        "refresh_token": refresh_token,
    })
    if resp.status_code != 200:
        print(f"Token exchange failed ({resp.status_code}): {resp.text}")
        return None

    tokens = resp.json()
    tokens["obtained_at"] = time.time()
    print("Authentication successful!\n")
    return tokens


def refresh_access_token(tokens):
    """Refresh access token if close to expiry."""
    elapsed = time.time() - tokens.get("obtained_at", 0)
    if elapsed < tokens.get("expires_in", 900) - 120:
        return tokens  # still valid

    resp = requests.post(TOKEN_URL, data={
        "grant_type": "refresh_token",
        "client_id": CLIENT_ID,
        "refresh_token": tokens["refresh_token"],
    })
    if resp.status_code == 200:
        tokens = resp.json()
        tokens["obtained_at"] = time.time()
        print("  (token refreshed)")
    else:
        print(f"  Token refresh failed ({resp.status_code})")
    return tokens


# --- API calls ---

def list_files(session, dok_nr):
    """Step 1: List all files for a certificate (public, no auth)."""
    prefix, suffix = dok_nr.split("/")
    url = f"{DOCUMENT_API}/document/{prefix}/{suffix}/files"
    resp = session.get(url)
    if resp.status_code == 200:
        return resp.json()
    print(f"  File listing failed ({resp.status_code})")
    return []


def download_cert_pdf(session, dok_nr, out_dir):
    """Step 2: Download generated certificate PDF (public, no auth)."""
    prefix, suffix = dok_nr.split("/")
    url = f"{DOCUMENT_API}/pdf/document/nonpreview/{prefix}/{suffix}"
    resp = session.get(url)
    if resp.status_code != 200:
        print(f"  Cert PDF failed ({resp.status_code})")
        return None

    # Check it's not an error PDF
    if b"ei leidnud" in resp.content[:500]:
        print(f"  Cert PDF not available (server returned error page)")
        return None

    filename = f"{prefix}_{suffix}_margis.pdf"
    path = out_dir / filename
    path.write_bytes(resp.content)
    return path


def download_file_by_id(session, file_id, filename, out_dir, tokens=None):
    """Step 3: Download attachment by fileId (requires auth)."""
    url = f"{FILE_API}/file/{file_id}"
    headers = {}
    if tokens:
        headers["Authorization"] = f"Bearer {tokens['access_token']}"

    resp = session.get(url, headers=headers)
    if resp.status_code == 401:
        print(f"    401 Unauthorized - need valid bearer token")
        return None
    if resp.status_code != 200:
        print(f"    Download failed ({resp.status_code})")
        return None

    # Sanitize filename
    safe_name = filename.replace("/", "_").replace("\\", "_")
    path = out_dir / safe_name
    path.write_bytes(resp.content)
    return path


# --- Main ---

def process_cert(session, dok_nr, tokens=None, list_only=False, pdf_only=False):
    """Process one certificate: list files, download PDF, download attachments."""
    prefix, suffix = dok_nr.split("/")
    cert_dir = OUTPUT_DIR / f"{prefix}_{suffix}"

    print(f"\n{'='*60}")
    print(f"Certificate: {dok_nr}")
    print(f"{'='*60}")

    # Step 1: List files
    files = list_files(session, dok_nr)
    print(f"\n  Files found: {len(files)}")

    for f in files:
        doc_type = f.get("docType", "?")
        fname = f.get("fileName", "?")
        fid = f.get("id", "?")
        att_type = f.get("attachmentType", "")
        tag = " [SIGNED DOC]" if att_type == "P" else ""
        print(f"    [{fid}] {doc_type}: {fname}{tag}")

    if list_only:
        return

    cert_dir.mkdir(parents=True, exist_ok=True)

    # Save file listing as JSON
    listing_path = cert_dir / "_file_listing.json"
    with open(listing_path, "w", encoding="utf-8") as fp:
        json.dump(files, fp, ensure_ascii=False, indent=2)

    # Step 2: Download cert PDF
    print(f"\n  Downloading cert PDF...")
    pdf_path = download_cert_pdf(session, dok_nr, cert_dir)
    if pdf_path:
        size_kb = pdf_path.stat().st_size / 1024
        print(f"    OK: {pdf_path.name} ({size_kb:.0f} KB)")

    if pdf_only:
        return

    # Step 3: Download attachments
    if not tokens:
        print(f"\n  Skipping attachment downloads (no auth token)")
        print(f"  Run with auth to download {len(files)} attachments")
        return

    attachments = [f for f in files if f.get("attachmentType") != "P"]
    if not attachments:
        print(f"\n  No attachments to download (only signed document)")
        return

    print(f"\n  Downloading {len(attachments)} attachments...")
    tokens = refresh_access_token(tokens)

    for f in attachments:
        fid = f["id"]
        fname = f.get("fileName", f"file_{fid}")
        doc_type = f.get("docType", "")

        path = download_file_by_id(session, fid, fname, cert_dir, tokens)
        if path:
            size_kb = path.stat().st_size / 1024
            print(f"    OK: {fname} ({size_kb:.0f} KB) [{doc_type}]")
        time.sleep(0.2)


def main():
    parser = argparse.ArgumentParser(description="Download EHR certificate files")
    parser.add_argument("dok_nrs", nargs="*", help="dok_nr values (e.g. 2411583/00052)")
    parser.add_argument("--from-file", help="Read dok_nr list from file (one per line)")
    parser.add_argument("--list-only", action="store_true", help="Only list files, don't download")
    parser.add_argument("--pdf-only", action="store_true", help="Only download cert PDF (no auth needed)")
    parser.add_argument("--no-auth", action="store_true", help="Skip auth prompt (public endpoints only)")
    args = parser.parse_args()

    # Collect dok_nrs
    dok_nrs = list(args.dok_nrs)
    if args.from_file:
        with open(args.from_file) as f:
            for line in f:
                line = line.strip()
                if line and "/" in line:
                    dok_nrs.append(line)

    if not dok_nrs:
        parser.print_help()
        print("\nExample: python3 download_cert_files.py 2411583/00052 2411584/00450")
        sys.exit(1)

    print(f"Certificates to process: {len(dok_nrs)}")

    # Auth (only needed for attachment downloads)
    tokens = None
    if not args.list_only and not args.pdf_only and not args.no_auth:
        tokens = get_token()

    session = requests.Session()
    session.headers.update({"Accept": "*/*"})

    for dok_nr in dok_nrs:
        process_cert(session, dok_nr, tokens=tokens,
                     list_only=args.list_only, pdf_only=args.pdf_only)

    print(f"\n{'='*60}")
    print(f"Done. Output: {OUTPUT_DIR}/")


if __name__ == "__main__":
    main()
