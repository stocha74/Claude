#!/usr/bin/env python3
"""
KAP (Kamuyu Aydinlatma Platformu) Excel File Downloader

Downloads financial disclosure Excel files from Turkey's Public Disclosure
Platform (www.kap.org.tr) for BIST-listed companies.

Usage examples:
    # Download financial report attachments for a specific company
    python kap_excel_downloader.py --ticker THYAO --days 365

    # Download all financial reports for multiple companies
    python kap_excel_downloader.py --ticker THYAO ASELS BIMAS --days 730

    # Download operating review reports
    python kap_excel_downloader.py --ticker THYAO --subject operating_review

    # Search all disclosures (not just financial) for a company
    python kap_excel_downloader.py --ticker THYAO --disclosure-class ODA --days 30

    # List all BIST companies
    python kap_excel_downloader.py --list-companies

    # Download latest disclosures (all companies, last N items)
    python kap_excel_downloader.py --latest 50
"""

import argparse
import json
import os
import re
import sys
import time
from datetime import datetime, timedelta
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup

BASE_URL = "https://www.kap.org.tr"

# KAP internal subject IDs for disclosure types
SUBJECT_IDS = {
    "financial_report": "4028328c594bfdca01594c0af9aa0057",
    "operating_review": "4028328d594c04f201594c5155dd0076",
}

# Common disclosure classes on KAP
DISCLOSURE_CLASSES = {
    "FR": "Financial Reports (Finansal Raporlar)",
    "ODA": "Material Event Disclosures (Ozel Durum Aciklamalari)",
    "DUY": "Announcements (Duyurular)",
    "BF": "Prospectus/Announcements",
    "HO": "Public Offering",
    "IHR": "Bond Issuance",
}

# File extensions considered as Excel files
EXCEL_EXTENSIONS = {".xlsx", ".xls", ".xlsm", ".xlsb", ".csv"}

# File extensions to download (Excel + PDF)
ALL_DOWNLOAD_EXTENSIONS = EXCEL_EXTENSIONS | {".pdf", ".zip"}

SESSION = requests.Session()
SESSION.headers.update(
    {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/120.0.0.0 Safari/537.36"
        ),
        "Accept": "application/json, text/html, */*",
        "Accept-Language": "tr-TR,tr;q=0.9,en-US;q=0.8,en;q=0.7",
        "Referer": "https://www.kap.org.tr/tr/bildirim-sorgu",
    }
)


def get_bist_companies():
    """Fetch the list of all BIST-listed companies from KAP."""
    url = f"{BASE_URL}/tr/bist-sirketler"
    resp = SESSION.get(url, timeout=30)
    resp.raise_for_status()

    soup = BeautifulSoup(resp.text, "html.parser")
    companies = []

    for row in soup.find_all(class_="w-clearfix w-inline-block comp-row"):
        ticker_el = row.select("div.comp-cell._04.vtable a.vcell")
        name_el = row.select("div.comp-cell._14.vtable a.vcell")
        city_el = row.select("div.comp-cell._12.vtable div.vcell")

        if ticker_el and name_el:
            link = ticker_el[0].get("href", "")
            companies.append(
                {
                    "ticker": ticker_el[0].text.strip(),
                    "name": name_el[0].text.strip(),
                    "summary_page": urljoin(BASE_URL, link),
                    "city": city_el[0].text.strip() if city_el else "",
                }
            )

    return companies


def get_company_id(summary_page_url):
    """Extract the MKK member OID (company ID) from the company summary page."""
    resp = SESSION.get(summary_page_url, timeout=30)
    resp.raise_for_status()
    soup = BeautifulSoup(resp.text, "html.parser")
    logo = soup.select("img.comp-logo")
    if logo:
        src = logo[0].get("src", "")
        # The company ID is the last path segment of the logo URL
        return src.split("/")[-1]
    return None


def find_company(ticker, companies=None):
    """Find a company by ticker symbol and return its details including company_id."""
    if companies is None:
        companies = get_bist_companies()

    for company in companies:
        if company["ticker"].upper() == ticker.upper():
            company_id = get_company_id(company["summary_page"])
            company["company_id"] = company_id
            return company

    return None


def search_disclosures(
    company_id,
    from_date,
    to_date,
    disclosure_class="FR",
    subject="financial_report",
):
    """
    Search for disclosures via KAP's internal API.

    Args:
        company_id: MKK member OID for the company.
        from_date: Start date (datetime.date or str YYYY-MM-DD).
        to_date: End date (datetime.date or str YYYY-MM-DD).
        disclosure_class: Disclosure class code (FR, ODA, DUY, etc.).
        subject: Subject type key from SUBJECT_IDS or a raw KAP subject ID.

    Returns:
        List of disclosure dicts from KAP API.
    """
    subject_id = SUBJECT_IDS.get(subject, subject)
    subject_list = [subject_id] if subject_id else []

    payload = {
        "fromDate": str(from_date),
        "toDate": str(to_date),
        "year": "",
        "prd": "",
        "term": "",
        "ruleType": "",
        "bdkReview": "",
        "disclosureClass": disclosure_class,
        "index": "",
        "market": "",
        "isLate": "",
        "subjectList": subject_list,
        "mkkMemberOidList": [company_id],
        "inactiveMkkMemberOidList": [],
        "bdkMemberOidList": [],
        "mainSector": "",
        "sector": "",
        "subSector": "",
        "memberType": "IGS",
        "fromSrc": "N",
        "srcCategory": "",
        "discIndex": [],
    }

    url = f"{BASE_URL}/tr/api/memberDisclosureQuery"
    resp = SESSION.post(url, json=payload, timeout=30)
    resp.raise_for_status()
    return resp.json()


def get_latest_disclosures(after_index=None):
    """
    Fetch the latest disclosures from KAP's real-time feed.

    Args:
        after_index: If provided, fetch disclosures after this index.

    Returns:
        List of disclosure dicts.
    """
    url = f"{BASE_URL}/tr/api/disclosures"
    params = {}
    if after_index is not None:
        params["afterDisclosureIndex"] = after_index

    resp = SESSION.get(url, params=params, timeout=30)
    resp.raise_for_status()
    return resp.json()


def get_disclosure_attachments(disclosure_index):
    """
    Scrape a disclosure page to find downloadable attachment links.

    Args:
        disclosure_index: The KAP disclosure index number.

    Returns:
        List of dicts with 'url', 'filename', and 'type' keys.
    """
    url = f"{BASE_URL}/tr/Bildirim/{disclosure_index}"
    resp = SESSION.get(url, timeout=30)
    resp.raise_for_status()

    soup = BeautifulSoup(resp.text, "html.parser")
    attachments = []

    # Method 1: Look for attachment links with the known CSS class
    for link in soup.select("a.modal-attachment"):
        href = link.get("href", "")
        if href:
            full_url = urljoin(BASE_URL, href)
            filename = href.split("/")[-1] if "/" in href else href
            # Try to get a better filename from link text
            link_text = link.get_text(strip=True)
            if link_text:
                filename = sanitize_filename(link_text)
            attachments.append(
                {"url": full_url, "filename": filename, "type": "attachment"}
            )

    # Method 2: Look for any download links containing /api/file/download/
    for link in soup.find_all("a", href=True):
        href = link["href"]
        if "/api/file/download/" in href or "/api/file/" in href:
            full_url = urljoin(BASE_URL, href)
            # Avoid duplicates
            if any(a["url"] == full_url for a in attachments):
                continue
            link_text = link.get_text(strip=True)
            filename = sanitize_filename(link_text) if link_text else href.split("/")[-1]
            attachments.append(
                {"url": full_url, "filename": filename, "type": "api_file"}
            )

    # Method 3: Look for links with Excel/PDF/ZIP extensions
    for link in soup.find_all("a", href=True):
        href = link["href"]
        lower_href = href.lower()
        if any(lower_href.endswith(ext) for ext in ALL_DOWNLOAD_EXTENSIONS):
            full_url = urljoin(BASE_URL, href)
            if any(a["url"] == full_url for a in attachments):
                continue
            filename = href.split("/")[-1]
            attachments.append(
                {"url": full_url, "filename": filename, "type": "direct_file"}
            )

    return attachments


def sanitize_filename(name):
    """Sanitize a string to be used as a safe filename."""
    # Remove or replace characters that are invalid in filenames
    name = re.sub(r'[<>:"/\\|?*]', "_", name)
    name = name.strip(". ")
    # Truncate very long filenames
    if len(name) > 200:
        name = name[:200]
    return name


def download_file(url, output_dir, filename=None, excel_only=False):
    """
    Download a file from the given URL.

    Args:
        url: The URL to download.
        output_dir: Directory to save the file in.
        filename: Optional filename override.
        excel_only: If True, only download files with Excel extensions.

    Returns:
        The path of the saved file, or None if skipped.
    """
    try:
        resp = SESSION.get(url, timeout=60, stream=True)
        resp.raise_for_status()
    except requests.RequestException as e:
        print(f"  [ERROR] Failed to download {url}: {e}")
        return None

    # Determine filename from Content-Disposition header or URL
    if filename is None:
        cd = resp.headers.get("Content-Disposition", "")
        if "filename=" in cd:
            # Extract filename from header
            match = re.findall(r'filename[^;=\n]*=(["\']?)(.+?)\1(;|$)', cd)
            if match:
                filename = match[0][1]
            else:
                # Try utf-8 encoded filename
                match = re.findall(r"filename\*=UTF-8''(.+?)($|;)", cd, re.IGNORECASE)
                if match:
                    from urllib.parse import unquote
                    filename = unquote(match[0][0])

    if filename is None:
        filename = url.split("/")[-1].split("?")[0]

    if not filename or filename == "download":
        # Generate a filename from the URL hash
        content_type = resp.headers.get("Content-Type", "")
        ext = guess_extension(content_type)
        filename = f"kap_file_{hash(url) % 100000}{ext}"

    # Add extension based on content type if filename lacks one
    _, ext = os.path.splitext(filename)
    if not ext:
        content_type = resp.headers.get("Content-Type", "")
        ext = guess_extension(content_type)
        filename = filename + ext

    # Filter by Excel extensions if requested
    if excel_only:
        _, ext = os.path.splitext(filename)
        if ext.lower() not in EXCEL_EXTENSIONS:
            print(f"  [SKIP] Not an Excel file: {filename}")
            return None

    os.makedirs(output_dir, exist_ok=True)
    filepath = os.path.join(output_dir, filename)

    # Avoid overwriting - add a counter suffix
    base, ext = os.path.splitext(filepath)
    counter = 1
    while os.path.exists(filepath):
        filepath = f"{base}_{counter}{ext}"
        counter += 1

    with open(filepath, "wb") as f:
        for chunk in resp.iter_content(chunk_size=8192):
            f.write(chunk)

    size_kb = os.path.getsize(filepath) / 1024
    print(f"  [OK] Saved: {filepath} ({size_kb:.1f} KB)")
    return filepath


def guess_extension(content_type):
    """Guess file extension from Content-Type header."""
    ct = content_type.lower()
    if "spreadsheet" in ct or "excel" in ct or "xlsx" in ct:
        return ".xlsx"
    if "ms-excel" in ct or "xls" in ct:
        return ".xls"
    if "pdf" in ct:
        return ".pdf"
    if "zip" in ct:
        return ".zip"
    if "csv" in ct:
        return ".csv"
    if "xml" in ct:
        return ".xml"
    if "html" in ct:
        return ".html"
    return ""


def download_disclosures_for_company(
    ticker,
    from_date,
    to_date,
    output_dir="downloads",
    disclosure_class="FR",
    subject="financial_report",
    excel_only=False,
):
    """
    Find and download all attachment files for a company's disclosures.

    Args:
        ticker: BIST ticker symbol (e.g., 'THYAO').
        from_date: Start date.
        to_date: End date.
        output_dir: Base output directory.
        disclosure_class: KAP disclosure class.
        subject: Subject type key.
        excel_only: Only download Excel files.

    Returns:
        List of downloaded file paths.
    """
    print(f"\n{'='*60}")
    print(f"Company: {ticker}")
    print(f"Period:  {from_date} to {to_date}")
    print(f"Class:   {disclosure_class} - {DISCLOSURE_CLASSES.get(disclosure_class, 'Custom')}")
    print(f"Subject: {subject}")
    print(f"{'='*60}")

    # Step 1: Find the company
    print(f"\n[1/4] Looking up company '{ticker}'...")
    company = find_company(ticker)
    if not company:
        print(f"  [ERROR] Company with ticker '{ticker}' not found on KAP.")
        print("  Use --list-companies to see all available tickers.")
        return []

    print(f"  Found: {company['name']} (ID: {company['company_id']})")

    # Step 2: Search for disclosures
    print(f"\n[2/4] Searching for disclosures...")
    disclosures = search_disclosures(
        company_id=company["company_id"],
        from_date=from_date,
        to_date=to_date,
        disclosure_class=disclosure_class,
        subject=subject,
    )

    if not disclosures:
        print("  No disclosures found for the given criteria.")
        return []

    print(f"  Found {len(disclosures)} disclosure(s).")

    # Step 3: Get attachment links from each disclosure
    print(f"\n[3/4] Scanning disclosures for attachments...")
    all_attachments = []
    for i, disc in enumerate(disclosures):
        disc_index = disc.get("disclosureIndex", "")
        disc_subject = disc.get("subject", "N/A")
        disc_date = disc.get("publishDate", disc.get("disclosureDate", "N/A"))
        year = disc.get("year", "")
        term = disc.get("ruleTypeTerm", "")
        print(f"\n  [{i+1}/{len(disclosures)}] #{disc_index}: {disc_subject}")
        print(f"           Date: {disc_date} | Period: {year} {term}")

        attachments = get_disclosure_attachments(disc_index)
        if attachments:
            print(f"           Found {len(attachments)} attachment(s)")
            for att in attachments:
                att["disclosure_index"] = disc_index
                att["disclosure_date"] = disc_date
                att["year"] = year
                att["term"] = term
            all_attachments.extend(attachments)
        else:
            print("           No downloadable attachments found.")

        # Rate limiting
        time.sleep(0.5)

    if not all_attachments:
        print("\n  No attachments found across all disclosures.")
        return []

    print(f"\n  Total attachments found: {len(all_attachments)}")

    # Step 4: Download files
    print(f"\n[4/4] Downloading files...")
    company_dir = os.path.join(output_dir, sanitize_filename(f"{ticker}_{company['name']}"))
    downloaded = []

    for att in all_attachments:
        period_label = f"{att.get('year', '')}_{att.get('term', '')}".strip("_").replace(" ", "")
        if period_label:
            save_dir = os.path.join(company_dir, period_label)
        else:
            save_dir = company_dir

        result = download_file(
            url=att["url"],
            output_dir=save_dir,
            filename=att.get("filename"),
            excel_only=excel_only,
        )
        if result:
            downloaded.append(result)

    print(f"\n  Downloaded {len(downloaded)} file(s) for {ticker}.")
    return downloaded


def download_latest(count=20, output_dir="downloads/latest", excel_only=False):
    """
    Download attachments from the latest KAP disclosures.

    Args:
        count: Number of latest disclosures to check.
        output_dir: Output directory.
        excel_only: Only download Excel files.

    Returns:
        List of downloaded file paths.
    """
    print(f"\nFetching latest disclosures from KAP...")
    disclosures = get_latest_disclosures()

    if not disclosures:
        print("No disclosures returned from KAP.")
        return []

    # Limit to requested count
    disclosures = disclosures[:count]
    print(f"Checking {len(disclosures)} latest disclosure(s) for attachments...\n")

    downloaded = []
    for i, disc in enumerate(disclosures):
        disc_index = disc.get("disclosureIndex", "")
        company = disc.get("companyName", disc.get("memberName", "Unknown"))
        subject = disc.get("subject", "N/A")
        print(f"  [{i+1}/{len(disclosures)}] #{disc_index}: {company} - {subject}")

        attachments = get_disclosure_attachments(disc_index)
        for att in attachments:
            result = download_file(
                url=att["url"],
                output_dir=output_dir,
                filename=att.get("filename"),
                excel_only=excel_only,
            )
            if result:
                downloaded.append(result)

        time.sleep(0.3)

    print(f"\nDownloaded {len(downloaded)} file(s) total.")
    return downloaded


def list_companies():
    """Print a formatted table of all BIST-listed companies."""
    print("Fetching BIST company list from KAP...\n")
    companies = get_bist_companies()

    if not companies:
        print("Failed to fetch company list.")
        return

    print(f"{'Ticker':<12} {'Company Name':<50} {'City':<20}")
    print("-" * 82)
    for c in sorted(companies, key=lambda x: x["ticker"]):
        print(f"{c['ticker']:<12} {c['name']:<50} {c['city']:<20}")

    print(f"\nTotal: {len(companies)} companies")


def main():
    parser = argparse.ArgumentParser(
        description="Download Excel files from KAP (www.kap.org.tr)",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  %(prog)s --ticker THYAO --days 365
  %(prog)s --ticker THYAO ASELS --days 730 --excel-only
  %(prog)s --ticker THYAO --subject operating_review
  %(prog)s --ticker THYAO --disclosure-class ODA --days 30
  %(prog)s --list-companies
  %(prog)s --latest 50
        """,
    )

    parser.add_argument(
        "--ticker",
        nargs="+",
        help="BIST ticker symbol(s) to download (e.g., THYAO ASELS BIMAS)",
    )
    parser.add_argument(
        "--days",
        type=int,
        default=365,
        help="Number of past days to search (default: 365)",
    )
    parser.add_argument(
        "--from-date",
        type=str,
        help="Start date in YYYY-MM-DD format (overrides --days)",
    )
    parser.add_argument(
        "--to-date",
        type=str,
        default=str(datetime.today().date()),
        help="End date in YYYY-MM-DD format (default: today)",
    )
    parser.add_argument(
        "--output-dir",
        type=str,
        default="downloads",
        help="Output directory (default: downloads)",
    )
    parser.add_argument(
        "--disclosure-class",
        type=str,
        default="FR",
        choices=list(DISCLOSURE_CLASSES.keys()),
        help="Disclosure class (default: FR = Financial Reports)",
    )
    parser.add_argument(
        "--subject",
        type=str,
        default="financial_report",
        choices=list(SUBJECT_IDS.keys()),
        help="Report subject type (default: financial_report)",
    )
    parser.add_argument(
        "--excel-only",
        action="store_true",
        help="Only download Excel files (skip PDFs, ZIPs, etc.)",
    )
    parser.add_argument(
        "--list-companies",
        action="store_true",
        help="List all BIST-listed companies and exit",
    )
    parser.add_argument(
        "--latest",
        type=int,
        metavar="N",
        help="Download attachments from the N latest disclosures",
    )

    args = parser.parse_args()

    # Mode 1: List companies
    if args.list_companies:
        list_companies()
        return

    # Mode 2: Latest disclosures
    if args.latest is not None:
        download_latest(
            count=args.latest,
            output_dir=os.path.join(args.output_dir, "latest"),
            excel_only=args.excel_only,
        )
        return

    # Mode 3: Company-specific download
    if not args.ticker:
        parser.error("Please provide --ticker, --list-companies, or --latest")

    to_date = args.to_date
    if args.from_date:
        from_date = args.from_date
    else:
        from_date = str(
            (datetime.strptime(to_date, "%Y-%m-%d") - timedelta(days=args.days)).date()
        )

    all_downloaded = []
    for ticker in args.ticker:
        downloaded = download_disclosures_for_company(
            ticker=ticker,
            from_date=from_date,
            to_date=to_date,
            output_dir=args.output_dir,
            disclosure_class=args.disclosure_class,
            subject=args.subject,
            excel_only=args.excel_only,
        )
        all_downloaded.extend(downloaded)

    print(f"\n{'='*60}")
    print(f"DONE - Total files downloaded: {len(all_downloaded)}")
    print(f"Output directory: {os.path.abspath(args.output_dir)}")
    print(f"{'='*60}")


if __name__ == "__main__":
    main()
