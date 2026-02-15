# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

Python CLI tool that downloads financial disclosure documents (Excel, PDF, ZIP) from Turkey's Public Disclosure Platform (KAP - www.kap.org.tr) for BIST-listed companies. Single-file script with no test suite or linting configuration.

## Commands

```bash
# Install dependencies
pip install -r requirements.txt

# Run the tool (examples)
python kap_excel_downloader.py --ticker THYAO --days 365
python kap_excel_downloader.py --ticker THYAO ASELS --days 730 --excel-only
python kap_excel_downloader.py --ticker THYAO --subject operating_review
python kap_excel_downloader.py --ticker THYAO --disclosure-class ODA --days 30
python kap_excel_downloader.py --list-companies
python kap_excel_downloader.py --latest 50
```

## Architecture

All code lives in `kap_excel_downloader.py` (~680 lines). Function-based design (no classes) with a shared `requests.Session` for HTTP persistence.

**Data flow:** CLI args → company lookup via KAP website scraping → disclosure search via KAP JSON API → attachment discovery by scraping disclosure pages (3 fallback methods) → file download to organized directories.

**Key function groups:**
- **Company discovery:** `get_bist_companies()`, `find_company()`, `get_company_id()` — scrapes company list and resolves MKK member OID from logo URL path
- **Disclosure search:** `search_disclosures()` (POST to `/tr/api/memberDisclosureQuery`), `get_latest_disclosures()` (GET `/tr/api/disclosures`)
- **Attachment extraction:** `get_disclosure_attachments()` — uses 3 cascading methods: CSS class `a.modal-attachment`, `/api/file/download/` URL pattern, file extension matching
- **Download:** `download_file()` with Content-Disposition parsing, content-type extension guessing, and filename deduplication via counter suffix
- **Orchestration:** `download_disclosures_for_company()`, `download_latest()`

**Output structure:** `downloads/<TICKER_CompanyName>/<Year_Term>/` for company downloads, `downloads/latest/` for latest feed.

## Conventions

- Dependencies: `requests` and `beautifulsoup4` only (specified in `requirements.txt`)
- Rate limiting: 0.5s sleep between disclosure page requests, 0.3s for latest feed
- Constants at module level: `SUBJECT_IDS`, `DISCLOSURE_CLASSES`, `EXCEL_EXTENSIONS`, `ALL_DOWNLOAD_EXTENSIONS`
- All KAP API interaction goes through the module-level `SESSION` object with Turkish locale headers
- Filenames are sanitized via `sanitize_filename()` (replaces invalid chars, truncates at 200 chars)
