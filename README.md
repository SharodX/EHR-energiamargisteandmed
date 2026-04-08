# EHR Energy Certificate Scrapers

Scrapers for extracting energy carrier data and downloading certificate files from the Estonian Building Register (Ehitisregister, EHR).

## What this does

Estonian building energy certificates (energiamaergised) contain carrier-level energy data - which fuels and energy sources a building uses, in what quantities. This data is available via EHR APIs but not through the standard data exports.

These scrapers extract:
- **Carrier data** (energiakandjate andmed) - per-certificate breakdown of energy carriers (electricity, district heating, fuels, etc.) with consumption quantities and specific usage values
- **Certificate files** (lisad) - the PDF certificate itself plus attachments (calculation inputs, results, explanatory notes)

## Scrapers

### 1. `scrape_ehr_v2.py` - v2 buildingData API (public, no auth)

Bulk scraper for **old-form** certificates (dotyID 11566-11577).

```bash
python3 scrape_ehr_v2.py --dry-run          # count buildings
python3 scrape_ehr_v2.py                     # full scrape (~5 min via bulk API)
python3 scrape_ehr_v2.py --extract --format csv  # re-extract CSV from raw JSON
```

**API endpoint:**
```
POST https://livekluster.ehr.ee/api/building/v2/buildingsData
Body: {"ehrCodes": ["101000361", "101000962", ...]}   (up to 500 per batch)
```

- Public, no authentication needed
- Returns carrier data for old dotyID only
- New dotyID (11583/11584) returns empty carrier arrays in this API

### 2. `scrape_document_api.py` - Document API (authenticated, OAuth2/TARA)

Scraper for **new-form** certificates (dotyID 11583 = ETA, 11584 = KEK). Also works for old-form.

```bash
python3 scrape_document_api.py --dry-run             # list certs to scrape
python3 scrape_document_api.py --test 10              # test 10 certs
python3 scrape_document_api.py --delay 0.1            # full scrape (~50 min)
python3 scrape_document_api.py --delay 0.1 --resume   # resume after interruption
```

**Two API calls per certificate:**
```
GET /api/document/v1/document/kek/{prefix}/{suffix}                          # metadata + enMargisId
GET /api/document/v1/document/{prefix}/{suffix}/kek/{enMargisId}/energiaandmed  # carrier data
```

- Requires OAuth2/TARA authentication (see below)
- Richer data model than v2: energy source type, carrier, multi-year data, PV export
- System types: TEHNO_SOOJUSA, TEHNO_ELEKLIIK, TEHNO_VENT, TEHNO_JAHUTUSA, TEHNO_TARBEVESI
- Distinguishes between regular and efficient district heating/cooling

### 3. `download_cert_files.py` - Certificate files & attachments

Downloads certificate PDFs and attachment files (lisad).

```bash
python3 download_cert_files.py --list-only 2411583/00052          # list files (no auth)
python3 download_cert_files.py --pdf-only 2411583/00052           # download cert PDF (no auth)
python3 download_cert_files.py 2411583/00052 2411584/00450        # full download (auth)
python3 download_cert_files.py --from-file dok_nrs.txt            # batch from file
```

**Three-step chain:**

| Step | Endpoint | Auth | Returns |
|------|----------|------|---------|
| 1. List files | `GET /document/v1/document/{prefix}/{suffix}/files` | Public | File IDs, names, types |
| 2. Cert PDF | `GET /document/v1/pdf/document/nonpreview/{prefix}/{suffix}` | Public | Generated cert PDF (3-4 pages) |
| 3. Attachments | `GET /file-upload-api/v1/file/{fileId}` | Bearer | Actual files (Lahteandmed, Tulemused, etc.) |

Typical ETA attachments: Lahteandmed.pdf, Tulemused.pdf (IDA ICE / other calc output), Seletuskiri, simulation appendices. KEK certs usually only have the signed .asice container.

Note: there is also an `archive/pdf` endpoint but it is unreliable - returns an error page PDF when no pre-stored archive exists. Use `nonpreview` instead (EHR generates the cert PDF on the fly).

## Source data

Both scraper scripts read from an XLSX export as their input:

**"Ehitise energiaklassi andmed.xlsx"** - download from:
https://livekluster.ehr.ee/ui/ehr/v1/infoportal/buildingenergy

This contains all valid and expired energy certificates with building EHR codes, addresses, certificate numbers, energy class, and ETA/KEK values. The scrapers filter this for the relevant dotyID range and use the EHR codes / dok_nr values to query the APIs.

Place the XLSX in the same directory as the scripts.

## Authentication setup

The v2 buildingData API is public. The Document API and file-upload-api require OAuth2/TARA authentication.

### Keycloak / Postman setup

| Field | Value |
|-------|-------|
| Grant Type | Authorization Code |
| Auth URL | `https://livekluster.ehr.ee/auth/realms/eehitus/protocol/openid-connect/auth` |
| Token URL | `https://livekluster.ehr.ee/auth/realms/eehitus/protocol/openid-connect/token` |
| Client ID | `portal` |
| Client Secret | *(empty - public client)* |
| Callback URL | `https://oauth.pstmn.io/v1/callback` |
| Scope | `openid profile email portal` |

Available to any authenticated EHR user via TARA (ID-card / Mobile-ID / Smart-ID). No special access request needed.

### How to authenticate

1. Install [Postman](https://www.postman.com/downloads/) (desktop version)
2. Create a new request, open the Authorization tab
3. Select OAuth 2.0, enter the settings above
4. Click "Get New Access Token" - opens TARA login
5. Log in with ID-card, Mobile-ID, or Smart-ID
6. Copy the `refresh_token` from the token response
7. Paste it when the scraper prompts

The scraper auto-refreshes the access token (15 min lifetime) using the refresh token (30 min sliding window).

### Token refresh (programmatic)

```bash
curl -s -X POST "https://livekluster.ehr.ee/auth/realms/eehitus/protocol/openid-connect/token" \
  -d "grant_type=refresh_token" \
  -d "client_id=portal" \
  -d "refresh_token=REFRESH_TOKEN_HERE"
```

### Keycloak discovery

```
https://livekluster.ehr.ee/auth/realms/eehitus/.well-known/openid-configuration
```

## Output format

### v2 scraper output

One row per energy carrier per certificate:

| Field | Description |
|-------|-------------|
| ehr_kood | Building EHR code |
| dok_nr | Certificate document number |
| dotyId | Document type ID |
| etaKekType | "ETA" or "KEK" |
| etaKekVal | ETA/KEK value (kWh/m2a) |
| energiaKlass | Energy class (A-H) |
| kytteTyyp | Carrier type code (ENT_ELEKTER, ENT_KAUGKYTE, ENT_KYTUS, ENT_KAUGJAHUTUS) |
| kytteLiik | Fuel subtype (ENK_MAAGAAS_M3, ENK_PUITPELLET_KG, etc.) |
| tarnEn | Delivered energy (kWh/a) |
| eksportEnergia | Exported energy, e.g. PV (kWh/a) |
| erikasutusKokku | Specific usage (kWh/m2a) |

### Document API scraper output

One row per energy carrier per year per certificate:

| Field | Description |
|-------|-------------|
| ehr_kood | Building EHR code |
| dok_nr | Certificate document number |
| etaKekType | "ETA" or "KEK" |
| etaKekVal | ETA/KEK value (kWh/m2a) |
| energiaKlass | Energy class (A-H) |
| hooneKategooria | Building category (e.g. "Korterelamu") |
| liik | System type (TEHNO_SOOJUSA, TEHNO_ELEKLIIK, etc.) |
| allikasTxt | Energy source (e.g. "katel", "soojuspump") |
| energiakandjaTxt | Energy carrier (e.g. "elekter", "soojus (tohus kaugkyte)") |
| aasta | Year (KEK: 2021-2023; ETA: null) |
| tarbitudKogus | Consumed quantity (kWh/a) |
| tarbitudErikasutus | Specific consumption (kWh/m2a) |
| exporditudKogus | Exported quantity (kWh/a) |
| toodetudKogus | Produced quantity (kWh/a) |

## Terminology

| Estonian | English | Description |
|---------|---------|-------------|
| ETA | Energy performance indicator | Calculated from standard usage profiles (modeled) |
| KEK | Weighted specific energy use | Based on actual metered consumption |
| energiamargis | Energy performance certificate (EPC) | |
| energiakandja | Energy carrier | Electricity, district heating, fuels, etc. |
| kaugkyte | District heating | "tohus" = efficient (lower weighting factor) |
| dotyId | Document type ID | Old form: 11566-11577; New form: 11583 (ETA), 11584 (KEK) |
| lisad | Attachments | Calculation inputs, results, explanatory notes |

## Requirements

- Python 3.10+
- `pip install openpyxl requests`
- XLSX source file (see "Source data" above)
- Postman desktop (for OAuth2 token, authenticated endpoints only)

## Swagger documentation

- Document API: https://swaggerui.ehr.ee/document_api
- File upload API: https://swaggerui.ehr.ee/file_upload_teenus
- Building data API: https://swaggerui.ehr.ee/ehitise_kehtivate_andmete_teenus

## License

MIT
