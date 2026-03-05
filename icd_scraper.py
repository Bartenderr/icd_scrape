"""
ICD-11 MMS Scraper
==================
Crawls the full ICD-11 Mortality and Morbidity Statistics (MMS) tree
via the local API and saves all codes, names, fully specified names,
and descriptions to an Excel file.

Usage:
    python3 icd_scraper.py [--url http://localhost:80] [--output icd11_data.xlsx]

Fields extracted per entity:
    - Code              : ICD-11 code (e.g. 1A00, may be empty for blocks)
    - Class Kind        : chapter | block | category
    - Block ID          : block identifier (e.g. BlockL1-1A0), if applicable
    - Code Range        : range for block entities (e.g. 1A00-1A40.Z)
    - Name              : entity title / label
    - Fully Specified Name : formal clinical name (from foundation entity)
    - Description       : definition / description (from foundation entity)
    - Depth             : hierarchy level (root chapters = 1)
    - Parent Code       : code of the parent entity
    - Foundation URI    : WHO foundation URI
"""

from __future__ import annotations
import argparse
import requests
import time
import logging
import re
import sys
from typing import Optional
from datetime import datetime
from pathlib import Path
import os
from dotenv import load_dotenv
import pandas as pd

load_dotenv()

# Logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s %(levelname)s %(message)s',
    handlers=[
        logging.StreamHandler(sys.stdout),
        logging.FileHandler('icd_scraper.log', encoding='utf-8')
    ]
)
log = logging.getLogger(__name__)

## Config

DEFAULT_BASE_URL = os.getenv("DEFAULT_BASE_URL", "http://localhost:80")
RELEASE = os.getenv("RELEASE", "2025-01").strip()
MMS_ROOT_PATH = f"/icd/release/11/{RELEASE}/mms"

HEADERS = {
    "API-Version": "v2",
    "Accept-Language": "en"
}

REQUEST_DELAY = float(os.getenv("REQUEST_DELAY", "0.05"))
MAX_RETRIES   = int(os.getenv("MAX_RETRIES", "3"))
RETRY_DELAY   = float(os.getenv("RETRY_DELAY", "2.0"))

# HTTP request session

session = requests.Session()
session.headers.update(HEADERS) ## v2 is the version of the API


def localize_url(base_url: str, who_url: str) -> str:
    """
    Convert a WHO canonical URL to a local API URL.
    Even though you are running the API locally on port 80, 
    the JSON data it returns contains links that point back to the official WHO website
    so you have to convert it here to make it work
    e.g. http://id.who.int/icd/release/11/2025-01/mms/123
         → http://localhost:80/icd/release/11/2025-01/mms/123
    """
    # Strip WHO origin and prepend local base
    for prefix in ("http://id.who.int", "https://id.who.int"):
        if who_url.startswith(prefix):
            return base_url + who_url[len(prefix):]
    # Already a local URL or unknown — return as-is
    return who_url


def get_json(url: str, retries: int = MAX_RETRIES) -> Optional[dict]:
    """GET a URL and return parsed JSON, with retry logic."""
    for attempt in range(1, retries + 1):
        try:
            resp = session.get(url, timeout=30)
            if resp.status_code == 200:
                return resp.json()
            log.warning(f"HTTP {resp.status_code} for {url}")
            return None
        except requests.exceptions.Timeout:
            log.warning(f"Timeout (attempt {attempt}) for {url}")
        except requests.exceptions.RequestException as e:
            log.warning(f"Request error (attempt {attempt}): {e}")
        if attempt < retries:
            time.sleep(RETRY_DELAY)
    log.error(f"Failed after {retries} attempts: {url}")
    return None


def clean_html(text: str) -> str:
    """Strip HTML tags from a string."""
    if not text:
        return ""
    return re.sub(r"<[^>]+>", "", text).strip()


def extract_value(obj) -> str:
    """Extract @value from a language object, or return plain string."""
    if obj is None:
        return ""
    if isinstance(obj, dict):
        return clean_html(obj.get("@value", ""))
    return clean_html(str(obj))


# Auto-detect release

def detect_release(base_url: str) -> str:
    """Try to detect the release ID by querying /icd/entity (foundation root)."""
    data = get_json(f"{base_url}/icd/entity")
    if data and "releaseId" in data:
        release = data["releaseId"]
        log.info(f"Detected release: {release}")
        return release
    log.warning(f"Could not detect release, defaulting to {RELEASE}")
    return RELEASE


# Foundation entity fetch

_foundation_cache: dict[str, dict] = {}


def fetch_foundation(base_url: str, foundation_uri: str) -> dict:
    """
    Fetch the foundation entity for a given URI.
    Returns a dict with 'fullySpecifiedName' and 'description'.
    Results are cached to avoid duplicate requests.
    """
    if foundation_uri in _foundation_cache:
        return _foundation_cache[foundation_uri]

    # Rewrite WHO URL to local API (e.g. http://id.who.int/... → http://localhost:80/...)
    local_uri = localize_url(base_url, foundation_uri)
    # Foundation URIs use /icd/entity/{id} path — keep as-is after localization
    url = local_uri

    data = get_json(url)
    result = {"fullySpecifiedName": "", "description": ""}

    if data:
        result["fullySpecifiedName"] = extract_value(data.get("fullySpecifiedName"))
        # definition may live here or on the MMS entity
        result["description"] = extract_value(data.get("definition"))

    _foundation_cache[foundation_uri] = result
    return result


# Go through the tree to find the entity and children 

def scrape_entity(
    base_url: str,
    url: str,
    depth: int,
    parent_code: str,
    records: list,
    visited: set,
    limit: Optional[int] = None
):
    """
    Go through the tree to find the entity and children.
    Appends one dict per entity to `records`.
    """
    if limit is not None and len(records) >= limit:
        return

    # Rewrite WHO URL to local API URL before fetching
    url = localize_url(base_url, url)

    if url in visited:
        return
    visited.add(url)

    time.sleep(REQUEST_DELAY)
    data = get_json(url)
    if not data:
        return

    code       = data.get("code", "") or ""
    class_kind = data.get("classKind", "")
    block_id   = data.get("blockId", "")
    code_range = data.get("codeRange", "")
    title      = extract_value(data.get("title"))
    definition = extract_value(data.get("definition"))  # may be on MMS entity
    source_uri = data.get("source", "")  # foundation URI

    # Fetch fully specified name from foundation entity
    fsn = ""
    if source_uri:
        found = fetch_foundation(base_url, source_uri)
        fsn = found["fullySpecifiedName"]
        # If definition missing on MMS, use foundation definition
        if not definition:
            definition = found["description"]

    record = {
        "Code":code,
        "Class Kind":class_kind,
        "Block ID":block_id,
        "Code Range":code_range,
        "Name":title,
        "Fully Specified Name":fsn,
        "Description":definition,
        "Depth":depth,
        "Parent Code":parent_code,
        "Foundation URI":source_uri,
    }
    records.append(record)

    # Log progress
    display = code or block_id or title[:30]
    log.info(f"{'  ' * depth}[{class_kind or 'root'}] {display} — {title}")

    # Recurse into children (URLs come back as WHO canonical; localize_url handles them)
    children = data.get("child", [])
    for child_url in children:
        if limit is not None and len(records) >= limit:
            break
        scrape_entity(base_url, child_url, depth + 1, code or block_id, records, visited, limit=limit)


# Main

def main():
    parser = argparse.ArgumentParser(description="ICD-11 MMS full tree scraper")
    parser.add_argument(
        "--url", default=DEFAULT_BASE_URL,
        help=f"ICD API base URL (default: {DEFAULT_BASE_URL})"
    )
    parser.add_argument(
        "--output", default=None,
        help="Output Excel filename (default: icd11_data_YYYYMMDD_HHMMSS.xlsx)"
    )
    parser.add_argument(
        "--limit", type=int, default=None,
        help="Limit number of entities to scrape (for testing)"
    )
    args = parser.parse_args()

    base_url = args.url.rstrip("/")
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_file = args.output or f"icd11_data_{timestamp}.xlsx"

    log.info("=" * 70)
    log.info("ICD-11 MMS Scraper")
    log.info(f"  API base URL : {base_url}")
    log.info(f"  Output file  : {output_file}")
    log.info("=" * 70)

    # Detect release and build MMS root URL
    release = detect_release(base_url)
    mms_root_url = f"{base_url}/icd/release/11/{release}/mms"
    log.info(f"MMS root URL : {mms_root_url}")

    # Fetch MMS root to get top-level children (chapters)
    root_data = get_json(mms_root_url)
    if not root_data:
        log.error("Failed to fetch MMS root. Check API URL and that server is running.")
        sys.exit(1)

    chapters = root_data.get("child", [])
    log.info(f"Found {len(chapters)} top-level chapters")

    # Crawl the entire tree
    records: list[dict] = []
    visited: set[str] = set()

    start = time.time()
    for i, chapter_url in enumerate(chapters, 1):
        if args.limit is not None and len(records) >= args.limit:
            break
        log.info(f"\n▶ Chapter {i}/{len(chapters)}: {chapter_url}")
        # localize_url applied inside scrape_entity for all URLs
        scrape_entity(base_url, chapter_url, depth=1,
                      parent_code="ROOT", records=records, visited=visited, limit=args.limit)

    elapsed = time.time() - start
    log.info(f"\nScraping complete in {elapsed:.1f}s — {len(records)} entities scraped")

    # Save to Excel
    log.info(f"Saving to {output_file} ...")
    df = pd.DataFrame(records, columns=[
        "Code", "Class Kind", "Block ID", "Code Range",
        "Name", "Fully Specified Name", "Description",
        "Depth", "Parent Code", "Foundation URI"
    ])

    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="ICD-11 MMS", index=False)

        # Auto-size columns
        ws = writer.sheets["ICD-11 MMS"]
        col_widths = {
            "A": 10,   # Code
            "B": 12,   # Class Kind
            "C": 18,   # Block ID
            "D": 16,   # Code Range
            "E": 50,   # Name
            "F": 55,   # Fully Specified Name
            "G": 80,   # Description
            "H": 8,    # Depth
            "I": 12,   # Parent Code
            "J": 55,   # Foundation URI
        }
        for col_letter, width in col_widths.items():
            ws.column_dimensions[col_letter].width = width

        # Color rows by class kind
        from openpyxl.styles import PatternFill, Font, Alignment

        chapter_fill  = PatternFill("solid", fgColor="1F4E79")  # dark blue
        block_fill    = PatternFill("solid", fgColor="2E75B6")  # mid blue
        category_fill = PatternFill("solid", fgColor="DDEEFF")  # light blue

        header_font = Font(bold=True, color="FFFFFF", size=11)
        chapter_font = Font(bold=True, color="FFFFFF", size=11)
        block_font   = Font(bold=True, color="FFFFFF", size=10)

        # Style header row
        for cell in ws[1]:
            cell.fill    = PatternFill("solid", fgColor="0B2E4E")
            cell.font    = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center",
                                       wrap_text=True)

        # Style data rows
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            kind = row[1].value or ""   # Class Kind column (B)
            depth_val = row[7].value or 0

            if kind == "chapter":
                fill = chapter_fill
                for cell in row:
                    cell.fill = fill
                    cell.font = chapter_font

            elif kind == "block":
                indent_lvl = depth_val - 1
                fill = PatternFill("solid",
                    fgColor="2E75B6" if indent_lvl <= 1 else "5B9BD5")
                for cell in row:
                    cell.fill = fill
                    cell.font = block_font
                    if hasattr(cell, 'value') and isinstance(cell.value, str):
                        cell.font = Font(bold=True, color="FFFFFF", size=10)

            else:  # category / leaf
                fill = PatternFill("solid",
                    fgColor="DDEEFF" if depth_val % 2 == 0 else "FFFFFF")
                for cell in row:
                    cell.fill = fill

            # Wrap description column
            row[6].alignment = Alignment(wrap_text=True, vertical="top")

        # Freeze header row
        ws.freeze_panes = "A2"

    # Summary
    chapters_count = df[df["Class Kind"] == "chapter"].shape[0]
    blocks_count = df[df["Class Kind"] == "block"].shape[0]
    cats_count = df[df["Class Kind"] == "category"].shape[0]
    with_code = df[df["Code"].str.len() > 0].shape[0]
    with_fsn = df[df["Fully Specified Name"].str.len() > 0].shape[0]
    with_desc = df[df["Description"].str.len() > 0].shape[0]

    log.info("\n" + "=" * 70)
    log.info("SUMMARY")
    log.info(f"  Total entities : {len(records)}")
    log.info(f"  Chapters       : {chapters_count}")
    log.info(f"  Blocks         : {blocks_count}")
    log.info(f"  Categories     : {cats_count}")
    log.info(f"  With code      : {with_code}")
    log.info(f"  With FSN       : {with_fsn}")
    log.info(f"  With description: {with_desc}")
    log.info(f"  Output saved to: {output_file}")
    log.info("=" * 70)

    print(f"\n Done! {len(records)} entities saved to → {output_file}")


if __name__ == "__main__":
    main()
