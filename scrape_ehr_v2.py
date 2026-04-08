#!/usr/bin/env python3
"""
EHR v2 Building Data API scraper — extracts carrier-level energy data.

The v2 Building Data API at livekluster.ehr.ee returns energy carrier data
(tarnEn, eksportEnergia, erikasutusKokku per energiaKandja) but ONLY for
old-format dotyId certificates (11566–11577). New dotyIds (11583/11584)
return empty carrier arrays.

Two fetch modes:
- **Bulk** (default): POST /v2/buildingsData with batches of 500 EHR codes.
  Saves raw JSON per batch, extracts carrier CSV in-flight. ~5 min total.
- **Per-building**: GET /v2/buildingData one at a time. ~18h for 37K buildings.

Usage:
    python3 scrape_ehr_v2.py --dry-run                # count target buildings only
    python3 scrape_ehr_v2.py                           # bulk fetch all (default)
    python3 scrape_ehr_v2.py --batch 100               # per-building: fetch 100 then stop
    python3 scrape_ehr_v2.py --extract                 # extract carrier data from raw JSONs
    python3 scrape_ehr_v2.py --extract --format csv    # output as CSV instead of JSON
    python3 scrape_ehr_v2.py --per-building            # use old per-building GET mode
"""

import argparse
import csv
import json
import os
import re
import sys
import time
import urllib.error
import urllib.request
from datetime import date, datetime
from pathlib import Path

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

SCRIPT_DIR = Path(__file__).parent
XLSX_PATH = SCRIPT_DIR / "Ehitise energiaklassi andmed.xlsx"
OUTPUT_DIR = SCRIPT_DIR / "ehr_v2_scrape"
RAW_DIR = OUTPUT_DIR / "raw"
PROGRESS_FILE = OUTPUT_DIR / "progress.json"

BASE_URL = "https://livekluster.ehr.ee/api/building/v2/buildingData"
BULK_URL = "https://livekluster.ehr.ee/api/building/v2/buildingsData"
USER_AGENT = "Mozilla/5.0 (compatible; ehr-epc-scraper/1.0)"
BULK_BATCH_SIZE = 500  # buildings per POST request

# Old dotyIds that have carrier data in v2
OLD_DOTY_IDS = {11566, 11567, 11569, 11573, 11574, 11576, 11577}

# Throttling
REQUEST_DELAY = 1.5       # seconds between requests
MAX_RETRIES = 3            # per-building retry attempts
COOLDOWN_EVERY = 50        # pause every N requests
COOLDOWN_SECS = 30         # how long to pause
MAX_CONSECUTIVE_ERRORS = 5 # escalate backoff after this many
HTTP_TIMEOUT = 60          # seconds


# ---------------------------------------------------------------------------
# XLSX parsing — extract target building list
# ---------------------------------------------------------------------------

def load_targets_from_xlsx(xlsx_path):
    """Parse xlsx to find buildings with at least one old-dotyId cert.

    Returns dict: {ehr_kood: [list of dok_nr with old dotyIds]}
    """
    try:
        from openpyxl import load_workbook
    except ImportError:
        print("ERROR: openpyxl not installed. Run: pip install openpyxl")
        sys.exit(1)

    print(f"Loading xlsx: {xlsx_path}")
    wb = load_workbook(xlsx_path, read_only=True, data_only=True)
    ws = wb.active

    # Find column indices from header row
    headers = [cell.value for cell in next(ws.iter_rows(min_row=1, max_row=1))]
    try:
        ehr_col = headers.index("ehr_kood")
        dok_col = headers.index("dok_nr")
    except ValueError as e:
        print(f"ERROR: Required column not found in xlsx: {e}")
        print(f"Available columns: {headers}")
        sys.exit(1)

    # Scan all rows — keep ALL buildings with at least one old-dotyId cert.
    # No expiry filtering: v2 API returns both KEHTIV and KEHTETU certs
    # with carrier data (~60% hit rate overall).
    buildings = {}  # ehr_kood → [dok_nr, ...]
    total_certs = 0
    old_doty_certs = 0

    for row in ws.iter_rows(min_row=2, values_only=True):
        total_certs += 1
        ehr_kood = row[ehr_col]
        dok_nr = row[dok_col]

        if not ehr_kood or not dok_nr:
            continue

        # Extract dotyId from dok_nr: "2011569/03560" → 11569
        # Format: {2-digit year}{dotyId}/{sequence}
        ehr_kood = str(ehr_kood).strip()
        dok_str = str(dok_nr).strip()
        m = re.match(r"^\d{2}(\d{5})/", dok_str)
        if not m:
            continue

        doty_id = int(m.group(1))
        if doty_id not in OLD_DOTY_IDS:
            continue

        old_doty_certs += 1
        if ehr_kood not in buildings:
            buildings[ehr_kood] = []
        buildings[ehr_kood].append(dok_str)

    wb.close()

    print(f"Total certs in xlsx: {total_certs}")
    print(f"Old-dotyId certs: {old_doty_certs}")
    print(f"Unique buildings to fetch: {len(buildings)}")

    return buildings


# ---------------------------------------------------------------------------
# Progress tracking
# ---------------------------------------------------------------------------

def load_progress():
    """Load progress file. Returns dict: {ehr_kood: {status, timestamp, ...}}"""
    if PROGRESS_FILE.exists():
        with open(PROGRESS_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return {}


def save_progress(progress):
    """Save progress file atomically."""
    tmp = PROGRESS_FILE.with_suffix(".tmp")
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(progress, f, ensure_ascii=False)
    tmp.replace(PROGRESS_FILE)


# ---------------------------------------------------------------------------
# HTTP fetching
# ---------------------------------------------------------------------------

def is_retriable_error(exc):
    """Check if an HTTP error is worth retrying."""
    if isinstance(exc, urllib.error.HTTPError):
        return exc.code in (500, 502, 503, 504, 429)
    if isinstance(exc, (urllib.error.URLError, TimeoutError, OSError)):
        return True
    return False


def fetch_building(ehr_kood):
    """Fetch v2 building data for a single EHR code. Returns (json_data, None) or (None, error_str)."""
    url = f"{BASE_URL}?ehr_code={ehr_kood}&json=true"
    req = urllib.request.Request(url)
    req.add_header("User-Agent", USER_AGENT)
    req.add_header("Accept", "application/json")

    for attempt in range(1, MAX_RETRIES + 1):
        try:
            with urllib.request.urlopen(req, timeout=HTTP_TIMEOUT) as resp:
                data = resp.read()
                return json.loads(data), None
        except Exception as e:
            if is_retriable_error(e) and attempt < MAX_RETRIES:
                wait = REQUEST_DELAY * (2 ** attempt)
                print(f"  Retry {attempt}/{MAX_RETRIES} for {ehr_kood} (wait {wait:.0f}s): {e}")
                time.sleep(wait)
            else:
                return None, str(e)

    return None, "max retries exceeded"


# ---------------------------------------------------------------------------
# Bulk POST scraping
# ---------------------------------------------------------------------------

BULK_RAW_DIR = OUTPUT_DIR / "bulk_raw"


def fetch_bulk(ehr_codes):
    """POST a batch of EHR codes to the bulk endpoint. Returns (json_data, error_str)."""
    body = json.dumps({"ehrCodes": ehr_codes}).encode("utf-8")
    req = urllib.request.Request(BULK_URL, data=body, method="POST")
    req.add_header("User-Agent", USER_AGENT)
    req.add_header("Content-Type", "application/json")
    req.add_header("Accept", "application/json")

    for attempt in range(1, MAX_RETRIES + 1):
        try:
            with urllib.request.urlopen(req, timeout=300) as resp:
                data = resp.read()
                return json.loads(data), None
        except Exception as e:
            if is_retriable_error(e) and attempt < MAX_RETRIES:
                wait = 5 * (2 ** attempt)
                print(f"  Retry {attempt}/{MAX_RETRIES} (wait {wait}s): {e}")
                time.sleep(wait)
            else:
                return None, str(e)
    return None, "max retries exceeded"


def extract_from_buildings(buildings_data, ehr_codes_set=None):
    """Extract carrier records from a bulk API response (list of building objects).

    Returns list of flat dicts (same schema as extract_carriers output).
    """
    records = []
    if not isinstance(buildings_data, list):
        buildings_data = [buildings_data]

    for bldg in buildings_data:
        if not isinstance(bldg, dict):
            continue

        ehitis = bldg.get("ehitis", bldg)

        # Resolve ehr_kood from the building data
        ehr_kood = None
        kujud = ehitis.get("ehitiseKujud", {})
        if isinstance(kujud, dict):
            rk = kujud.get("ruumikuju", [])
            if isinstance(rk, list) and rk:
                ehr_kood = rk[0].get("ehrKood")
            elif isinstance(rk, dict):
                ehr_kood = rk.get("ehrKood")
        if not ehr_kood:
            # fallback — try top-level
            ehr_kood = ehitis.get("ehrKood", "")

        # Certs
        em = ehitis.get("ehitiseEnergiamargised", {})
        certs = []
        if isinstance(em, dict):
            certs = em.get("energiamargis", [])
        elif isinstance(em, list):
            certs = em
        if not isinstance(certs, list):
            certs = [certs] if certs else []

        for cert in certs:
            if not isinstance(cert, dict):
                continue
            dok_nr = cert.get("dok_nr", cert.get("dokNr", ""))
            eta_kek_type = cert.get("etaKekType", "")
            eta_kek_val = cert.get("etaKekVal")
            energia_klass = cert.get("energiaKlass", "")
            dok_seisund = cert.get("seisund", cert.get("dokSeisund", ""))
            koetav_pind = cert.get("koetavPind")
            energia_kaal_kasutus = cert.get("energiaKaalKasutus")

            doty_id = None
            if dok_nr:
                dm = re.match(r"^\d{2}(\d{5})/", str(dok_nr))
                if dm:
                    doty_id = int(dm.group(1))

            kasutused = cert.get("energiakasutused", {})
            carriers = []
            if isinstance(kasutused, dict):
                carriers = kasutused.get("energiaKandja", [])
            elif isinstance(kasutused, list):
                carriers = kasutused
            if not isinstance(carriers, list):
                carriers = []

            base = {
                "ehr_kood": ehr_kood,
                "dok_nr": dok_nr,
                "dotyId": doty_id,
                "etaKekType": eta_kek_type,
                "etaKekVal": eta_kek_val,
                "energiaKlass": energia_klass,
                "energiaKaalKasutus": energia_kaal_kasutus,
                "koetavPind": koetav_pind,
                "dokSeisund": dok_seisund,
            }

            if not carriers:
                records.append({**base,
                    "kytteTyyp": None, "kytteTyypTxt": None,
                    "kytteLiik": None, "kytteLiikTxt": None,
                    "tarnEn": None, "tarnEnKK": None,
                    "tarnEnKKYhik": None,
                    "eksportEnergia": None, "erikasutusKokku": None,
                })
                continue

            for carrier in carriers:
                if not isinstance(carrier, dict):
                    continue
                records.append({**base,
                    "kytteTyyp": carrier.get("kytteTyyp", ""),
                    "kytteTyypTxt": carrier.get("kytteTyypTxt", ""),
                    "kytteLiik": carrier.get("kytteLiik", ""),
                    "kytteLiikTxt": carrier.get("kytteLiikTxt", ""),
                    "tarnEn": carrier.get("tarnEn"),
                    "tarnEnKK": carrier.get("tarnEnKK"),
                    "tarnEnKKYhik": carrier.get("tarnEnKKYhik", ""),
                    "eksportEnergia": carrier.get("eksportEnergia"),
                    "erikasutusKokku": carrier.get("erikasutusKokku"),
                })

    return records


def scrape_bulk(targets, dry_run=False):
    """Bulk-fetch all buildings using POST /v2/buildingsData.

    Saves raw JSON per batch and extracts carrier CSV in-flight.
    """
    BULK_RAW_DIR.mkdir(parents=True, exist_ok=True)

    all_ehr_codes = list(targets.keys())
    total = len(all_ehr_codes)
    num_batches = (total + BULK_BATCH_SIZE - 1) // BULK_BATCH_SIZE

    print(f"\nBulk mode: {total} buildings in {num_batches} batches of {BULK_BATCH_SIZE}")

    if dry_run:
        print("\n--dry-run: not fetching.")
        return

    # Check which batches already done
    done_batches = set()
    for f in BULK_RAW_DIR.glob("batch_*.json"):
        try:
            n = int(f.stem.split("_")[1])
            done_batches.add(n)
        except (ValueError, IndexError):
            pass

    # CSV output — append mode to handle resume
    csv_path = OUTPUT_DIR / "carrier_data.csv"
    csv_existed = csv_path.exists() and csv_path.stat().st_size > 0
    fieldnames = [
        "ehr_kood", "dok_nr", "dotyId", "etaKekType", "etaKekVal",
        "energiaKlass", "energiaKaalKasutus", "koetavPind", "dokSeisund",
        "kytteTyyp", "kytteTyypTxt", "kytteLiik", "kytteLiikTxt",
        "tarnEn", "tarnEnKK", "tarnEnKKYhik", "eksportEnergia", "erikasutusKokku",
    ]

    # If resuming with existing CSV, skip header; if fresh start, truncate
    if done_batches and csv_existed:
        csv_mode = "a"
        write_header = False
        print(f"Resuming: {len(done_batches)} batches already done, appending to CSV")
    else:
        csv_mode = "w"
        write_header = True
        done_batches = set()  # start fresh if CSV was reset

    csv_file = open(csv_path, csv_mode, encoding="utf-8", newline="")
    writer = csv.DictWriter(csv_file, fieldnames=fieldnames)
    if write_header:
        writer.writeheader()

    start_time = time.time()
    total_records = 0
    total_certs = 0
    errors = 0

    try:
        for batch_idx in range(num_batches):
            if batch_idx in done_batches:
                continue

            start = batch_idx * BULK_BATCH_SIZE
            end = min(start + BULK_BATCH_SIZE, total)
            batch_codes = all_ehr_codes[start:end]

            print(f"  Batch {batch_idx+1}/{num_batches} ({len(batch_codes)} buildings)...", end="", flush=True)
            t0 = time.time()

            data, error = fetch_bulk(batch_codes)

            if data is None:
                print(f" ERROR: {error}")
                errors += 1
                time.sleep(10)
                continue

            elapsed_req = time.time() - t0

            # Save raw JSON
            raw_path = BULK_RAW_DIR / f"batch_{batch_idx:04d}.json"
            with open(raw_path, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False)
            raw_size_mb = raw_path.stat().st_size / (1024 * 1024)

            # Extract carrier records in-flight
            records = extract_from_buildings(data)
            writer.writerows(records)
            csv_file.flush()

            total_records += len(records)
            total_certs += sum(1 for r in records if r.get("kytteTyyp") is not None or r.get("dok_nr"))

            overall_elapsed = time.time() - start_time
            batches_done = batch_idx + 1 - len(done_batches) + (len(done_batches) if batch_idx not in done_batches else 0)
            print(f" {elapsed_req:.1f}s, {raw_size_mb:.0f}MB raw, {len(records)} rows | "
                  f"total: {total_records} rows, {overall_elapsed:.0f}s elapsed")

            # Brief pause between batches
            time.sleep(2)

    finally:
        csv_file.close()

    elapsed = time.time() - start_time
    csv_size = csv_path.stat().st_size / (1024 * 1024)
    print(f"\n{'='*60}")
    print(f"Done. Batches: {num_batches} | Errors: {errors} | Time: {elapsed:.0f}s ({elapsed/60:.1f}min)")
    print(f"Carrier CSV: {csv_path} ({csv_size:.1f}MB, {total_records} rows)")
    print(f"Raw JSON batches: {BULK_RAW_DIR}/")


# ---------------------------------------------------------------------------
# Per-building scrape loop (legacy)
# ---------------------------------------------------------------------------

def scrape(targets, batch_size=None, dry_run=False):
    """Fetch v2 data for all target buildings.

    Args:
        targets: dict {ehr_kood: [dok_nr list]}
        batch_size: stop after N successful fetches (None = all)
        dry_run: just count, don't fetch
    """
    # Ensure output dirs exist
    RAW_DIR.mkdir(parents=True, exist_ok=True)

    progress = load_progress()

    # Filter out already-done buildings
    todo = [ehr for ehr in targets if ehr not in progress or progress[ehr].get("status") == "error"]
    done_count = len(targets) - len(todo)

    print(f"\nTargets: {len(targets)} buildings")
    print(f"Already done: {done_count}")
    print(f"Remaining: {len(todo)}")

    if dry_run:
        print("\n--dry-run: not fetching.")
        return

    if not todo:
        print("\nAll buildings already fetched!")
        return

    if batch_size:
        todo = todo[:batch_size]
        print(f"Batch size: {batch_size} (processing {len(todo)} buildings)")

    start_time = time.time()
    fetched = 0
    errors = 0
    consecutive_errors = 0

    for i, ehr_kood in enumerate(todo):
        # Progress log every 50 buildings
        if i > 0 and i % 50 == 0:
            elapsed = time.time() - start_time
            rate = fetched / elapsed if elapsed > 0 else 0
            remaining = len(todo) - i
            eta_secs = remaining / rate if rate > 0 else 0
            eta_h = eta_secs / 3600
            print(f"\n--- Progress: {i}/{len(todo)} | "
                  f"fetched={fetched} errors={errors} | "
                  f"{rate:.1f} req/s | ETA: {eta_h:.1f}h ---\n")

        # Cooldown pause
        if i > 0 and i % COOLDOWN_EVERY == 0:
            print(f"  Cooldown pause ({COOLDOWN_SECS}s)...")
            time.sleep(COOLDOWN_SECS)

        # Consecutive error backoff
        if consecutive_errors >= MAX_CONSECUTIVE_ERRORS:
            wait = min(120, COOLDOWN_SECS * 2)
            print(f"  {consecutive_errors} consecutive errors — extended pause ({wait}s)...")
            time.sleep(wait)

        # Fetch
        data, error = fetch_building(ehr_kood)
        timestamp = time.strftime("%Y-%m-%dT%H:%M:%S")

        if data is not None:
            # Save raw JSON
            out_path = RAW_DIR / f"{ehr_kood}.json"
            with open(out_path, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)

            progress[ehr_kood] = {"status": "ok", "timestamp": timestamp}
            fetched += 1
            consecutive_errors = 0
            print(f"  [{i+1}/{len(todo)}] {ehr_kood} — OK ({out_path.stat().st_size // 1024}KB)")
        else:
            progress[ehr_kood] = {"status": "error", "timestamp": timestamp, "error": error}
            errors += 1
            consecutive_errors += 1
            print(f"  [{i+1}/{len(todo)}] {ehr_kood} — ERROR: {error}")

        # Save progress every 10 buildings
        if (i + 1) % 10 == 0:
            save_progress(progress)

        # Polite delay
        time.sleep(REQUEST_DELAY)

    # Final save
    save_progress(progress)

    elapsed = time.time() - start_time
    print(f"\n{'='*60}")
    print(f"Done. Fetched: {fetched} | Errors: {errors} | Time: {elapsed/3600:.1f}h")
    print(f"Progress saved to: {PROGRESS_FILE}")


# ---------------------------------------------------------------------------
# Post-processing: extract carrier data
# ---------------------------------------------------------------------------

def extract_carriers(output_format="json"):
    """Extract carrier-level energy data from raw JSON files.

    Produces one record per certificate × energy carrier combination.
    """
    if not RAW_DIR.exists():
        print(f"ERROR: Raw data directory not found: {RAW_DIR}")
        sys.exit(1)

    json_files = sorted(RAW_DIR.glob("*.json"))
    print(f"Processing {len(json_files)} raw JSON files...")

    records = []
    buildings_processed = 0
    certs_found = 0
    carriers_found = 0

    for jf in json_files:
        with open(jf, "r", encoding="utf-8") as f:
            data = json.load(f)

        ehr_kood = jf.stem
        buildings_processed += 1

        # Navigate to EPC data — v2 nests under ehitis.ehitiseEnergiamargised
        ehitis = data.get("ehitis", data)
        certs = []

        # v2 returns energiamargised at multiple levels
        em = ehitis.get("ehitiseEnergiamargised", {})
        if isinstance(em, dict):
            certs = em.get("energiamargis", [])
        elif isinstance(em, list):
            certs = em

        if not isinstance(certs, list):
            certs = [certs] if certs else []

        for cert in certs:
            if not isinstance(cert, dict):
                continue

            # v2 uses dok_nr (underscore), v3 uses dokNr (camelCase)
            dok_nr = cert.get("dok_nr", cert.get("dokNr", ""))
            eta_kek_type = cert.get("etaKekType", "")
            eta_kek_val = cert.get("etaKekVal")
            energia_klass = cert.get("energiaKlass", "")
            dok_seisund = cert.get("seisund", cert.get("dokSeisund", ""))
            koetav_pind = cert.get("koetavPind")
            energia_kaal_kasutus = cert.get("energiaKaalKasutus")

            # Extract dotyId from dok_nr (e.g. "1511569/03016" → 11569)
            doty_id = None
            if dok_nr:
                dm = re.match(r"^\d{2}(\d{5})/", str(dok_nr))
                if dm:
                    doty_id = int(dm.group(1))

            certs_found += 1

            # Carrier data
            kasutused = cert.get("energiakasutused", {})
            carriers = []
            if isinstance(kasutused, dict):
                carriers = kasutused.get("energiaKandja", [])
            elif isinstance(kasutused, list):
                carriers = kasutused

            if not isinstance(carriers, list):
                carriers = []

            base = {
                "ehr_kood": ehr_kood,
                "dok_nr": dok_nr,
                "dotyId": doty_id,
                "etaKekType": eta_kek_type,
                "etaKekVal": eta_kek_val,
                "energiaKlass": energia_klass,
                "energiaKaalKasutus": energia_kaal_kasutus,
                "koetavPind": koetav_pind,
                "dokSeisund": dok_seisund,
            }

            if not carriers:
                # No carrier data (new dotyId or archive cert) — still record the cert
                records.append({**base,
                    "kytteTyyp": None, "kytteTyypTxt": None,
                    "kytteLiik": None, "kytteLiikTxt": None,
                    "tarnEn": None, "tarnEnKK": None,
                    "tarnEnKKYhik": None,
                    "eksportEnergia": None, "erikasutusKokku": None,
                })
                continue

            for carrier in carriers:
                if not isinstance(carrier, dict):
                    continue
                carriers_found += 1
                records.append({**base,
                    "kytteTyyp": carrier.get("kytteTyyp", ""),
                    "kytteTyypTxt": carrier.get("kytteTyypTxt", ""),
                    "kytteLiik": carrier.get("kytteLiik", ""),
                    "kytteLiikTxt": carrier.get("kytteLiikTxt", ""),
                    "tarnEn": carrier.get("tarnEn"),
                    "tarnEnKK": carrier.get("tarnEnKK"),
                    "tarnEnKKYhik": carrier.get("tarnEnKKYhik", ""),
                    "eksportEnergia": carrier.get("eksportEnergia"),
                    "erikasutusKokku": carrier.get("erikasutusKokku"),
                })

    print(f"\nBuildings: {buildings_processed}")
    print(f"Certificates: {certs_found}")
    print(f"Carrier records: {carriers_found}")
    print(f"Total output rows: {len(records)}")

    # Write output
    if output_format == "csv":
        out_path = OUTPUT_DIR / "carrier_data.csv"
        if records:
            fieldnames = list(records[0].keys())
            with open(out_path, "w", encoding="utf-8", newline="") as f:
                writer = csv.DictWriter(f, fieldnames=fieldnames)
                writer.writeheader()
                writer.writerows(records)
    else:
        out_path = OUTPUT_DIR / "carrier_data.json"
        with open(out_path, "w", encoding="utf-8") as f:
            json.dump(records, f, ensure_ascii=False, indent=2)

    print(f"Output: {out_path} ({out_path.stat().st_size // 1024}KB)")


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(description="EHR v2 Building Data API scraper")
    parser.add_argument("--dry-run", action="store_true",
                        help="Count target buildings without fetching")
    parser.add_argument("--per-building", action="store_true",
                        help="Use old per-building GET mode instead of bulk POST")
    parser.add_argument("--batch", type=int, default=None,
                        help="Per-building mode: process at most N buildings then stop")
    parser.add_argument("--extract", action="store_true",
                        help="Extract carrier data from already-fetched raw JSONs")
    parser.add_argument("--format", choices=["json", "csv"], default="json",
                        help="Output format for --extract (default: json)")
    parser.add_argument("--xlsx", type=str, default=None,
                        help="Path to xlsx file (default: auto-detect)")
    args = parser.parse_args()

    if args.extract:
        extract_carriers(output_format=args.format)
        return

    xlsx_path = Path(args.xlsx) if args.xlsx else XLSX_PATH
    if not xlsx_path.exists():
        print(f"ERROR: xlsx not found: {xlsx_path}")
        sys.exit(1)

    targets = load_targets_from_xlsx(xlsx_path)

    if args.per_building or args.batch:
        scrape(targets, batch_size=args.batch, dry_run=args.dry_run)
    else:
        scrape_bulk(targets, dry_run=args.dry_run)


if __name__ == "__main__":
    main()
