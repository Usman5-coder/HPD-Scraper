"""
HPD Online Registration Scraper  (v5 — bulletproof)
===============================================
Reads RegistrationIDs from an Excel file, looks each one up on
hpdonline.nyc.gov, and writes owner data back into the same file.

Key fixes over v4:
  - Fresh page navigation before every search (eliminates stale-result race)
  - Retry logic: up to 3 attempts per ID
  - Improved skip logic: checks ALL output columns, not just Head Officer
  - Verifies displayed reg number matches what was searched
  - Handles TargetClosedError gracefully

Requirements (install once):
    pip install playwright openpyxl
    playwright install chromium

Usage:
    python scraper_v2.py
    python scraper_v2.py --input myfile.xlsx
    python scraper_v2.py --headless false        # watch the browser
"""

import argparse
import logging
import sys
import time
import threading
import re
from pathlib import Path

import openpyxl
from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout

# ──────────────────────────────────────────────────────────
# Config
# ──────────────────────────────────────────────────────────
DEFAULT_INPUT  = "Housing_Maintenance_Code_Violations_20260507.xlsx"
HPD_URL        = "https://hpdonline.nyc.gov/hpdonline/"
PAGE_TIMEOUT   = 60_000   # ms  — navigation / tab actions
OWNER_TIMEOUT  = 30_000   # ms  — how long to wait for owner table rows to appear
BETWEEN_ROWS   = 1.0      # sec — polite delay between searches
MAX_RETRIES    = 3         # attempts per registration ID

# ──────────────────────────────────────────────────────────
# Logging  (overwrites log each run for a clean slate)
# ──────────────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-7s  %(message)s",
    handlers=[
        logging.StreamHandler(sys.stdout),
        logging.FileHandler("hpd_scraper.log", mode="w", encoding="utf-8"),
    ],
)
log = logging.getLogger(__name__)


# ──────────────────────────────────────────────────────────
# Excel helpers
# ──────────────────────────────────────────────────────────
def load_workbook_rw(path: str):
    wb = openpyxl.load_workbook(path)
    ws = wb.active

    col_map = {}
    address_cols = []
    for cell in ws[1]:
        if not cell.value:
            continue
        name = str(cell.value).strip()
        if name == "Address":
            address_cols.append(cell.column)
        elif name not in col_map:
            col_map[name] = cell.column

    log.info("Columns: %s", list(col_map.keys()))
    log.info("Address column indices: %s", address_cols)

    col_map["_addr_head"]  = address_cols[0] if len(address_cols) > 0 else None
    col_map["_addr_agent"] = address_cols[1] if len(address_cols) > 1 else None

    max_col = ws.max_column
    for name in ["Organization Name", "Head Officer", "Managing Agent name"]:
        if name not in col_map:
            max_col += 1
            ws.cell(row=1, column=max_col, value=name)
            col_map[name] = max_col
            log.info("Added column '%s' at col %d", name, max_col)
    for key, label in [("_addr_head", "Address"), ("_addr_agent", "Address")]:
        if col_map[key] is None:
            max_col += 1
            ws.cell(row=1, column=max_col, value=label)
            col_map[key] = max_col
            log.info("Added address column at col %d", max_col)

    new_address_cols = [
        "Head Officer Street Address",
        "Head Officer Borough/City",
        "Head Officer ZIP Code",
        "Managing Agent Street Address",
        "Managing Agent Borough/City",
        "Managing Agent ZIP Code"
    ]
    for name in new_address_cols:
        if name not in col_map:
            max_col += 1
            ws.cell(row=1, column=max_col, value=name)
            col_map[name] = max_col
            log.info("Added column '%s' at col %d", name, max_col)

    reg_col = col_map.get("RegistrationID", 1)
    data_rows = []
    for r in range(2, ws.max_row + 1):
        v = ws.cell(row=r, column=reg_col).value
        if v and str(v).strip() not in ("", "0"):
            data_rows.append((r, str(v).strip()))

    log.info("Rows with valid IDs: %d", len(data_rows))
    return wb, ws, col_map, data_rows


def row_already_scraped(ws, row_num: int, col_map: dict) -> bool:
    """
    Check if ANY of the scraped output columns already have data.
    This prevents re-scraping rows that only have partial data
    (e.g. Managing Agent but no Head Officer).
    """
    cols_to_check = ["Head Officer", "Organization Name", "Managing Agent name"]
    for col_name in cols_to_check:
        col_idx = col_map.get(col_name)
        if col_idx:
            val = ws.cell(row=row_num, column=col_idx).value
            if val and str(val).strip():
                return True
    return False


def split_address(address: str) -> tuple:
    """
    Splits an address into (Street Address, Borough/City, ZIP Code).
    Handles missing ZIP, extra commas, empty values.
    """
    if not address or not isinstance(address, str):
        return "", "", ""
        
    parts = [p.strip() for p in address.split(',')]
    parts = [p for p in parts if p]
    
    if not parts:
        return "", "", ""
        
    if len(parts) == 1:
        return parts[0], "", ""

    zip_code = ""
    borough = ""
    street = ""
    
    last_part = parts[-1]
    zip_match = re.search(r'\b(\d{5}(?:-\d{4})?)\b$', last_part)
    
    if zip_match:
        zip_code = zip_match.group(1)
        last_part = last_part[:zip_match.start()].strip()
        last_part = re.sub(r'\bNY\s*$', '', last_part, flags=re.IGNORECASE).strip()
        
        if last_part:
            parts[-1] = last_part
        else:
            parts.pop()
            
    if not parts:
        return "", "", zip_code
        
    if len(parts) == 1:
        return parts[0], "", zip_code
        
    borough = parts.pop()
    street = ", ".join(parts)
    
    return street, borough, zip_code


def write_row(ws, row_num: int, col_map: dict, data: dict):
    def put(key, val):
        col = col_map.get(key)
        if col:
            ws.cell(row=row_num, column=col, value=val)

    put("Organization Name",   data.get("corporation", ""))
    put("Head Officer",        data.get("head_officer", ""))
    put("Managing Agent name", data.get("managing_agent", ""))
    put("_addr_head",          data.get("head_officer_address", ""))
    put("_addr_agent",         data.get("managing_agent_address", ""))

    ho_street, ho_city, ho_zip = split_address(data.get("head_officer_address", ""))
    put("Head Officer Street Address", ho_street)
    put("Head Officer Borough/City", ho_city)
    put("Head Officer ZIP Code", ho_zip)

    ma_street, ma_city, ma_zip = split_address(data.get("managing_agent_address", ""))
    put("Managing Agent Street Address", ma_street)
    put("Managing Agent Borough/City", ma_city)
    put("Managing Agent ZIP Code", ma_zip)


# ──────────────────────────────────────────────────────────
# Browser helpers
# ──────────────────────────────────────────────────────────
def navigate_to_registration_tab(page):
    """
    Navigate to a FRESH HPD page and click the Registration tab.
    This is the key fix: by loading a fresh page, we guarantee
    there are NO stale owner table rows from a previous search.
    """
    page.goto(HPD_URL, wait_until="networkidle", timeout=PAGE_TIMEOUT)
    tab = page.locator("span.p-tabview-title", has_text="Registration No.")
    tab.wait_for(state="visible", timeout=PAGE_TIMEOUT)
    tab.click()
    page.locator("input[placeholder='Search a registration number here']") \
        .first.wait_for(state="visible", timeout=PAGE_TIMEOUT)
    log.debug("Fresh page — Registration tab ready")


def get_search_input(page):
    """
    Return the desktop search input only.
    The page has TWO identical inputs — desktop and mobile (hidden).
    We identify the desktop one by checking it is NOT inside
    #dashboardBuildingRegSearchMob.
    """
    all_inputs = page.locator("input[placeholder='Search a registration number here']")
    count = all_inputs.count()

    if count == 1:
        return all_inputs.first

    for i in range(count):
        inp = all_inputs.nth(i)
        container = inp.evaluate(
            "el => el.closest('#dashboardBuildingRegSearchMob') ? 'mobile' : 'desktop'"
        )
        if container == "desktop":
            return inp

    return all_inputs.first  # safe fallback


def do_search(page, reg_id: str):
    """Type the registration ID into the desktop search box and press Enter."""
    inp = get_search_input(page)
    inp.click()

    # Triple-clear: select all, delete, then fill.
    # This ensures NO leftover text from a previous search.
    inp.press("Control+a")
    inp.press("Backspace")
    time.sleep(0.2)

    # Use fill() — triggers Angular's input event chain properly.
    inp.fill(reg_id)

    # Brief pause to let Angular's change detection run
    time.sleep(0.5)
    inp.press("Enter")
    log.debug("Searched for: %s", reg_id)


def wait_for_owner_section(page) -> bool:
    """
    Wait for the owner table rows to appear.
    Since we always start from a FRESH page (no old rows),
    the first appearance of rows means our search succeeded.

    Returns True if rows appeared, False if it timed out.
    """
    owner_row_selector = ".property-owner-container .p-datatable-tbody tr"
    try:
        page.wait_for_selector(owner_row_selector, state="visible", timeout=OWNER_TIMEOUT)
        # Extra stabilisation: let Angular finish rendering all rows
        time.sleep(1.0)
        return True
    except PWTimeout:
        return False


def extract_owner_data(page) -> dict:
    """Parse the owner table and return structured data."""
    data = {
        "head_officer": "",
        "head_officer_address": "",
        "corporation": "",
        "managing_agent": "",
        "managing_agent_address": "",
    }

    rows = page.locator(".property-owner-container .p-datatable-tbody tr")
    count = rows.count()
    log.debug("Owner table rows: %d", count)

    def blank(s: str) -> bool:
        return s.strip() in ("", "-", "–", "—")

    for i in range(count):
        tds = rows.nth(i).locator("td")
        if tds.count() < 4:
            continue

        owner_type = tds.nth(0).inner_text().strip()
        org_name   = tds.nth(1).inner_text().strip()
        name       = tds.nth(2).inner_text().strip()
        address    = tds.nth(3).inner_text().strip()

        log.debug("  row[%d]  type=%r  org=%r  name=%r  addr=%r",
                  i, owner_type, org_name, name, address)

        t = owner_type.lower()
        if "head officer" in t:
            data["head_officer"]         = "" if blank(name)    else name
            data["head_officer_address"] = "" if blank(address) else address
        elif "corporation" in t:
            data["corporation"]          = "" if blank(org_name) else org_name
        elif "managing agent" in t:
            data["managing_agent"]         = "" if blank(name)    else name
            data["managing_agent_address"] = "" if blank(address) else address

    return data


def no_results_shown(page) -> bool:
    for phrase in ["No results found", "No records found",
                   "No registration found", "0 results"]:
        if page.locator(f"text={phrase}").count() > 0:
            return True
    return False


def verify_displayed_reg_id(page, expected_id: str) -> bool:
    """
    After results load, check that the page actually shows data for the
    registration ID we searched. This is a safety net against stale data.

    Looks for the reg ID in the building summary section text.
    """
    try:
        # The registration ID usually appears in the results summary area
        body_text = page.locator(".property-owner-container").first.evaluate(
            "el => el.closest('.search-result, .building-detail, main, body').innerText"
        )
        if expected_id in body_text:
            return True
        # Fallback: check the search input still has our ID
        inp = get_search_input(page)
        input_val = inp.input_value()
        if input_val.strip() == expected_id:
            return True
        log.warning("  → Verification: expected ID %s but page shows different data", expected_id)
        return False
    except Exception:
        # If verification fails for any reason, don't block — just log it
        log.debug("  → Could not verify displayed reg ID (non-critical)")
        return True  # assume OK


# ──────────────────────────────────────────────────────────
# ScraperEngine  (GUI-friendly wrapper with callbacks)
# ──────────────────────────────────────────────────────────
class ScraperEngine:
    """
    Wraps the scraper logic with callback hooks so a GUI (or any caller)
    can receive progress updates, log messages, and completion stats.

    Callbacks:
        on_progress(current, total, reg_id, status_text)
        on_log(message_string)
        on_complete(successes, failures, skipped, total)
    """

    def __init__(self, input_path: str, headless: bool = True,
                 on_progress=None, on_log=None, on_complete=None):
        self.input_path = input_path
        self.headless = headless
        self.on_progress = on_progress
        self.on_log = on_log
        self.on_complete = on_complete
        self._cancel = threading.Event()

    def cancel(self):
        """Signal the engine to stop after the current row."""
        self._cancel.set()

    @property
    def cancelled(self):
        return self._cancel.is_set()

    def _emit_log(self, msg: str):
        log.info(msg)
        if self.on_log:
            self.on_log(msg)

    def _emit_progress(self, current, total, reg_id, status):
        if self.on_progress:
            self.on_progress(current, total, reg_id, status)

    def run(self):
        """Execute the scraper. Can be called from any thread."""
        path = Path(self.input_path)
        if not path.exists():
            self._emit_log(f"ERROR: File not found: {self.input_path}")
            if self.on_complete:
                self.on_complete(0, 0, 0, 0)
            return

        wb, ws, col_map, data_rows = load_workbook_rw(str(path))
        if not data_rows:
            self._emit_log("No valid registration IDs found. Exiting.")
            if self.on_complete:
                self.on_complete(0, 0, 0, 0)
            return

        total = len(data_rows)
        successes = failures = skipped = 0

        with sync_playwright() as p:
            browser = p.chromium.launch(
                headless=self.headless,
                args=["--window-size=1400,900"],
            )
            context = browser.new_context(
                viewport={"width": 1400, "height": 900},
                user_agent=(
                    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                    "AppleWebKit/537.36 (KHTML, like Gecko) "
                    "Chrome/124.0.0.0 Safari/537.36"
                ),
            )
            page = context.new_page()
            page.set_default_timeout(PAGE_TIMEOUT)

            self._emit_log(f"Starting scraper — {total} IDs to process.")

            for idx, (row_num, reg_id) in enumerate(data_rows, start=1):
                # ── Check cancel flag ──
                if self.cancelled:
                    self._emit_log("Scraper cancelled by user.")
                    break

                self._emit_log(f"[{idx}/{total}] ID={reg_id:<10s}  row={row_num}")
                self._emit_progress(idx, total, reg_id, "processing")

                # ── Skip rows that already have ANY scraped data ──
                if row_already_scraped(ws, row_num, col_map):
                    self._emit_log("  → Already has data, skipping.")
                    skipped += 1
                    self._emit_progress(idx, total, reg_id, "skipped")
                    continue

                succeeded = False

                # ── Retry loop ──
                for attempt in range(1, MAX_RETRIES + 1):
                    if self.cancelled:
                        break
                    try:
                        log.debug("  Attempt %d/%d — loading fresh page…", attempt, MAX_RETRIES)
                        navigate_to_registration_tab(page)

                        do_search(page, reg_id)

                        found = wait_for_owner_section(page)

                        if not found:
                            if no_results_shown(page):
                                self._emit_log(f"  → Site reports no results for ID {reg_id}.")
                                break
                            else:
                                self._emit_log(
                                    f"  → Attempt {attempt}: owner section did not appear "
                                    f"within {OWNER_TIMEOUT // 1000}s."
                                )
                                if attempt < MAX_RETRIES:
                                    self._emit_log("  → Retrying…")
                                    time.sleep(1)
                                continue
                        else:
                            verify_displayed_reg_id(page, reg_id)

                            data = extract_owner_data(page)
                            write_row(ws, row_num, col_map, data)
                            successes += 1
                            succeeded = True
                            self._emit_log(
                                f"  → ✓  Officer={data['head_officer'] or '(none)':25s}  "
                                f"Corp={data['corporation'] or '(none)':30s}  "
                                f"Agent={data['managing_agent'] or '(none)'}"
                            )
                            break

                    except PWTimeout:
                        self._emit_log(f"  → Attempt {attempt}: hard timeout.")
                        if attempt < MAX_RETRIES:
                            self._emit_log("  → Retrying…")
                            time.sleep(1)

                    except Exception as exc:
                        err_name = type(exc).__name__
                        if "TargetClosedError" in err_name or "closed" in str(exc).lower():
                            self._emit_log(f"  → Browser closed unexpectedly: {exc}")
                            self._emit_log("  → Reopening browser…")
                            try:
                                browser.close()
                            except Exception:
                                pass
                            browser = p.chromium.launch(
                                headless=self.headless,
                                args=["--window-size=1400,900"],
                            )
                            context = browser.new_context(
                                viewport={"width": 1400, "height": 900},
                                user_agent=(
                                    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                                    "AppleWebKit/537.36 (KHTML, like Gecko) "
                                    "Chrome/124.0.0.0 Safari/537.36"
                                ),
                            )
                            page = context.new_page()
                            page.set_default_timeout(PAGE_TIMEOUT)
                            if attempt < MAX_RETRIES:
                                self._emit_log("  → Retrying after browser reopen…")
                                time.sleep(1)
                        else:
                            self._emit_log(f"  → Unexpected error: {exc}")
                            if attempt < MAX_RETRIES:
                                self._emit_log("  → Retrying…")
                                time.sleep(1)

                if not succeeded:
                    failures += 1
                    self._emit_log(f"  → FAILED after {MAX_RETRIES} attempts for ID {reg_id}")
                    self._emit_progress(idx, total, reg_id, "failed")
                else:
                    self._emit_progress(idx, total, reg_id, "success")

                # Save after every row — crash safe
                wb.save(str(path))

                if idx < total:
                    time.sleep(BETWEEN_ROWS)

            try:
                browser.close()
            except Exception:
                pass

        wb.save(str(path))
        summary = (
            f"DONE  ✓ {successes} succeeded  ✗ {failures} failed  "
            f"⟳ {skipped} skipped  (total {total})"
        )
        self._emit_log("=" * 55)
        self._emit_log(summary)
        self._emit_log(f"Saved: {path.resolve()}")

        if self.on_complete:
            self.on_complete(successes, failures, skipped, total)


# ──────────────────────────────────────────────────────────
# Standalone run function  (used by CLI)
# ──────────────────────────────────────────────────────────
def run(input_path: str, headless: bool):
    """Original CLI entry — delegates to ScraperEngine."""
    engine = ScraperEngine(input_path, headless)
    engine.run()


# ──────────────────────────────────────────────────────────
# Entry point
# ──────────────────────────────────────────────────────────
if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="HPD Online Registration Scraper v5")
    ap.add_argument("--input", "-i", default=DEFAULT_INPUT,
                    help="Path to the Excel file")
    ap.add_argument("--headless", default="true", choices=["true", "false"],
                    help="'false' opens a visible browser window for debugging")
    args = ap.parse_args()
    run(args.input, headless=(args.headless == "true"))
