import asyncio
from pathlib import Path
from playwright.async_api import async_playwright, TimeoutError as PlaywrightTimeoutError
from captcha_solver import predict
from config import URL, MAX_RETRY, HEADLESS, SOURCE, NUMBER_OF_LOG_FILE
import logging
from datetime import datetime
import pandas as pd
import re
import json
import random
from boq_parser import parse_boq
import warnings
from openpyxl.styles.stylesheet import Stylesheet
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

# Define a reasonable range for delays
MIN_DELAY = 0.5
MAX_DELAY = 1

# --- Base directories ---
BASE_DIR = Path(__file__).parent
OUTPUT_JSON_DIR = BASE_DIR / "parsed_results"
LOG_DIR = BASE_DIR / "logs"
FAILED_TENDERS_DIR = BASE_DIR / "failed_tenders"

# --- Ensure directories exist ---
for d in [OUTPUT_JSON_DIR, LOG_DIR, FAILED_TENDERS_DIR]:
    d.mkdir(parents=True, exist_ok=True)

# --- Utility: keep only latest N files ---
def limit_files(directory: Path, pattern: str, limit: int = NUMBER_OF_LOG_FILE):
    files = sorted(directory.glob(pattern), key=lambda f: f.stat().st_mtime)
    if len(files) > limit:
        for old_file in files[: len(files) - limit]:
            try:
                old_file.unlink()
                print(f" Deleted old file: {old_file.name}")
            except Exception as e:
                print(f" Failed to delete {old_file.name}: {e}")

# --- Clean up old files before creating new ones ---
limit_files(LOG_DIR, "tender_scraper_*.log")
limit_files(OUTPUT_JSON_DIR, "result_*.json")
limit_files(BASE_DIR, "failed_tender_scraper_*.csv")

# --- New file paths ---
FAILED_TENDERS = []
FAILED_TENDERS_FILE = BASE_DIR / f"failed_tender_scraper_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"
output_file = OUTPUT_JSON_DIR / f"result_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json"
log_file = LOG_DIR / f"tender_scraper_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log"

# --- Configure logging ---
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
    handlers=[
        logging.FileHandler(log_file, encoding='utf-8'),
        logging.StreamHandler()
    ]
)

logger = logging.getLogger(__name__)
logger.info(f"Logging initialized. All logs are being written to: {log_file}")

# Use relative paths for better portability
DOWNLOAD_DIR = Path(__file__).parent / "downloaded/test/"
# FIX: Use parents=True to ensure all intermediate directories ('downloaded') are created.
DOWNLOAD_DIR.mkdir(parents=True, exist_ok=True) 

# NEW OUTPUT FILE PATH (CHANGED TO CSV)
OUTPUT_CSV_FILE = Path(__file__).parent / "scraped_aoc_data.csv"

# Define the required final column headers
FINAL_CSV_HEADERS = [
    "Tender ID",
    "Tender Name",
    "Buyer Name",
    "Buyer GSTN",
    "Buyer PAN",
    "Buyer Rank",
    "Tender Issuing Authority",
    "City",
    "Pincode",
    "Est. Value",
    "e-Published Date",
    "Item Name",
    # "Tender Category",
    "Quantity",
    "Unit Type",
    "Item Estimated Rate",
    "Item Offered Value",
    "Tender Status",
    "AOC Date",
    "Awarded Value",
    # "Tender247 BOQ ID",
    "Tender reference no"
]

# Global counter to track total rows saved incrementally
total_rows_saved = 0

from datetime import datetime

# --- Batch insert configuration ---
from asgiref.sync import sync_to_async
from tender_batch import import_tenders_batch

BATCH_BUFFER = []       # shared global memory buffer
BATCH_SIZE = 10         # insert after every 10 tenders

@sync_to_async
def _sync_import_tenders(batch):
    """Safely call Django DB insert function inside async code."""
    import_tenders_batch(batch)


def normalize_date(raw_date: str) -> str | None:
    if not raw_date:
        return None

    raw_date = raw_date.strip()
    
    # Support common date formats seen in tenders
    date_formats = [
        "%d-%b-%Y",   # 01-Oct-2025
        "%d/%b/%Y",   # 01/Oct/2025
        "%d/%m/%Y",   # 01/10/2025
        "%d-%m-%Y",   # 01-10-2025
        "%d-%B-%Y",   # 01-October-2025
        "%d/%B/%Y",   # 01/October/2025
    ]

    for fmt in date_formats:
        try:
            dt = datetime.strptime(raw_date, fmt)
            # Output format: dd/MM/yyyy
            return dt.strftime("%d/%m/%Y")
        except ValueError:
            continue
    
    # If no format matched
    return None





def clean_tender_title(raw_title: str) -> str:
    """
    Cleans the raw tender title string by removing extraneous system headers,
    'Created By', 'Created Date/Time', 'Tender ID', leaving only the core title,
    and prioritizing the content within the first set of square brackets [].
    """
    if not raw_title:
        return ''
    
    raw_title = raw_title.strip(' "\'\n\r').strip()
    tender_name = ''
    
    # 1. PRIMARY RULE: Extract content inside the FIRST [ and ] 
    match_brackets = re.search(r'\[(.*?)\]', raw_title, flags=re.DOTALL)
    if match_brackets:
        # Use the content of the first bracket as the base title
        tender_name = match_brackets.group(1).strip()
    
    # 2. SECONDARY RULE: Look for the definitive title marker (Tender Title or Name of Work)
    if not tender_name:
        match_tag = re.search(
            r'(?:Tender Title|Name of Work|Title)\s*:\s*(.+?)(?=Created Date/Time|Tender ID|Contract No|SCHEDULE OF WORK|$)', 
            raw_title, 
            flags=re.IGNORECASE | re.DOTALL
        )
        if match_tag:
            tender_name = match_tag.group(1).strip()
        else:
             # Fallback to the aggressively cleaned version if no explicit tag or bracket is found.
             tender_name = raw_title
    
    final_title = ''
    # 3. Aggressive Cleanup of known noise (applied to whatever was determined as 'tender_name')
    if tender_name:
        # Remove 'Created By: XXX' and 'Created Date/Time: XXX'
        tender_name = re.sub(r'Created By:.*', '', tender_name, flags=re.IGNORECASE).strip()
        tender_name = re.sub(r'Created Date/Time:.*', '', tender_name, flags=re.IGNORECASE).strip()
        
        # Remove "Tender ID: XXX"
        tender_name = re.sub(r'Tender ID:\s*[\d\w_]+', '', tender_name, flags=re.IGNORECASE).strip()

        # Remove system names/common boilerplate that may have been at the start
        tender_name = re.sub(r'Government eProcurement System\s*', '', tender_name, flags=re.IGNORECASE).strip()
        
        # Remove the Tender Inviting Authority line if it's still present
        tender_name = re.sub(r'Tender Inviting Authority:.*', '', tender_name, flags=re.IGNORECASE).strip()
        
        # Remove the Contract No line if it's still present
        tender_name = re.sub(r'Contract No:.*', '', tender_name, flags=re.IGNORECASE).strip()
        
        # Remove the Schedule of Work section header
        tender_name = re.sub(r'SCHEDULE OF WORK / ITEM\(S\).*', '', tender_name, flags=re.IGNORECASE | re.DOTALL).strip()

        # Remove any stray starting/ending quotes or newlines
        final_title = tender_name.strip(' "\'\n\r:').strip()
    
    return final_title if 'final_title' in locals() else tender_name












async def extract_tender_financial_details(detail_page):
    """
    Extracts:
    - Tender ID
    - Tender Reference Number
    - Awarded Values (AOC Table)
    - Contract Value
    """
    awarded_values = {}
    tender_ref_no = ""
    tender_id = ""
    tender_issuing_authority = ""
    contract_value = None  #  NEW FIELD

    # --- Extract Tender ID ---
    try:
        id_label = await detail_page.query_selector(
            "xpath=//td[b[contains(text(), 'Tender ID')]]/following-sibling::td"
        )
        if id_label:
            tender_id = (await id_label.inner_text()).strip()
        else:
            logger.warning("Tender ID element not found.")
    except Exception as e:
        logger.error(f"Error extracting Tender ID: {e}")

    # --- Extract Tender Ref No ---
    try:
        ref_label = await detail_page.query_selector(
            "xpath=//td[b[contains(text(), 'Tender Ref No')]]/following-sibling::td"
        )
        if ref_label:
            tender_ref_no = (await ref_label.inner_text()).strip()
        else:
            logger.warning("Tender Ref No element not found.")
    except Exception as e:
        logger.error(f"Error extracting Tender Ref No: {e}")

    # --- Extract Awarded Values (AOC list) ---
    try:
        await detail_page.wait_for_selector("table#bidAocTableView tbody", timeout=5000)
        rows = await detail_page.query_selector_all("table#bidAocTableView tbody tr")

        awarded_values = {}

        for row in rows:
            row_text = (await row.inner_text()).strip().lower()
            if "s.no" in row_text or "awarded bids list" in row_text:
                continue

            cells = await row.query_selector_all("td")
            if len(cells) >= 5:
                bid_id = (await cells[1].inner_text()).strip()
                bidder_name = (await cells[2].inner_text()).strip().upper()
                awarded_value_raw = (await cells[4].inner_text()).strip().replace(',', '')

                try:
                    awarded_value = float(awarded_value_raw) if awarded_value_raw else awarded_value_raw
                except ValueError:
                    awarded_value = None

                awarded_values[bid_id] = {
                    "bidder_name": bidder_name,
                    "awarded_value": awarded_value
                }

        # ---  Extract Tender Issuing Authority ---
        el = await detail_page.query_selector(
            "xpath=//td[b[contains(text(),'Organisation Chain')]]/following-sibling::td"
        )
        if el:
            tender_issuing_authority = (await el.inner_text()).strip()

        # ---  Extract Contract Value ---
        try:
            contract_el = await detail_page.query_selector(
                "xpath=//td[contains(normalize-space(text()), 'Contract Value')]/following-sibling::td"
            )
            if contract_el:
                contract_text = (await contract_el.inner_text()).strip()
                # Example: "INR 1,500,000" → 1500000.0
                cleaned = re.sub(r"[^\d.]", "", contract_text)
                contract_value = float(cleaned) if cleaned else None
                logger.info(f"Extracted Contract Value: {contract_value}")
        except Exception as ce:
            logger.warning(f"Failed to extract Contract Value: {ce}")

        logger.info(
            f"Awarded values extracted: {awarded_values, tender_ref_no, tender_id, tender_issuing_authority, contract_value}"
        )

    except Exception as e:
        logger.warning(f"Awarded Values table not found or error: {e}")

    #  Return contract_value as 5th element (non-breaking for old logic)
    return awarded_values, tender_ref_no, tender_id, tender_issuing_authority, contract_value


def normalize_bidder_rank(raw_rank: str) -> str:
    """
    Normalizes bidder rank to standard format (L1, L2, L3, H1, H2, etc.)
    
    Handles variations like:
    - "1", "L-1", "L1", "l1", "L-1 Bidder" → "L1"
    - "100", "L-100", "L100", "L100 Bidder" → "L100"
    - "H1", "h1", "H-1", "H1 Bidder" → "H1"
    - "H100", "H-100" → "H100"
    - etc.
    """
    if not raw_rank:
        return ""
    
    # Normalize whitespace and case
    rank = raw_rank.strip().upper()
    
    # Remove trailing text like "Bidder", "BID", "Bid", etc.
    # Split on space and take first part
    rank = rank.split()[0] if ' ' in rank else rank
    
    # Remove hyphens (L-1 → L1, L-100 → L100, H-1 → H1, H-100 → H100)
    rank = rank.replace('-', '')
    
    # Handle numeric-only input (1 → L1, 100 → L100, etc.)
    if rank.isdigit():
        return f"L{rank}"
    
    # Handle H followed by digits (H1, H100, etc.)
    if rank.startswith('H') and len(rank) >= 2:
        remainder = rank[1:]
        if remainder.isdigit():  # H1, H100, etc.
            return rank
    
    # Handle L followed by digits (L1, L100, etc.)
    if rank.startswith('L') and len(rank) >= 2:
        remainder = rank[1:]
        if remainder.isdigit():  # L1, L100, etc.
            return rank
    
    # If nothing matched, return as-is (shouldn't happen with valid input)
    return rank if rank else ""

def clean_awarded_value(value: str) -> str:
    """
    Cleans the awarded value string by removing the literal phrase 'Awarded Value'.
    """
    if not value:
        return ''
    # Remove the literal string and clean commas/spaces
    cleaned = str(value).replace('Awarded Value', '').strip().replace(',', '')
    return cleaned




async def solve_captcha(page):
    captcha_element = await page.query_selector("img#captchaImage")
    if not captcha_element:
        logger.error("CAPTCHA image not found")
        await page.goto(URL, timeout=30000)
        captcha_element = await page.query_selector("img#captchaImage")
        if not captcha_element:
             raise ValueError("CAPTCHA image not found after reload")

    captcha_bytes = await captcha_element.screenshot()
    captcha_text = await predict(captcha_bytes, expected_len=6)
    logger.info(f"[OCR raw='{captcha_text}'] [filtered='{captcha_text}']")
    logger.info(f"Predicted CAPTCHA: {captcha_text}")
    await page.fill("input#captchaText", captcha_text)
    return captcha_text


async def is_invalid_captcha(page) -> bool:
    error_element = await page.query_selector("table.message_box .error b")
    if error_element:
        text = (await error_element.inner_text()).strip()
        if "Invalid Captcha" in text:
            logger.warning("Invalid CAPTCHA detected on page")
            return True
    return False

async def find_boq_link(detail_page):
    """
    Robust BOQ Comparative Chart link detection with proper waiting and retries.
    Returns an ElementHandle or None.
    """
    # Ensure page had a chance to load dynamic content
    try:
        await detail_page.wait_for_load_state("networkidle", timeout=15000)
    except Exception:
        try:
            await detail_page.wait_for_load_state("domcontentloaded", timeout=8000)
        except:
            pass

    selectors = [
        "//a[@id='BOQ']",
        "//a[@id='CHART']",
        "//a[contains(text(),'BOQ')]",
        "//a[contains(text(),'Comparative')]",
        "//a[contains(text(),'Comparative Chart')]",
        "//a[contains(translate(text(),'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'),'boq')]",
        "//a[contains(translate(text(),'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'),'comparative')]",
        "//a[contains(@title,'BOQ')]",
        "//a[contains(@title,'Comparative')]",
        "//a[contains(@href,'BOQ')]",
        "//a[contains(@href,'component=BOQ')]",
        # generic finance links
        "//a[contains(translate(text(),'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'),'finance')]",
        "//a[contains(translate(text(),'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'),'summary')]",
    ]

    # Try multiple attempts with scrolling (lazy loaded content)
    for attempt in range(3):
        for xpath in selectors:
            try:
                link = await detail_page.query_selector(f"xpath={xpath}")
                if link:
                    try:
                        if await link.is_visible():
                            logger.debug(f"Found BOQ link with selector: {xpath}")
                            return link
                    except:
                        # If is_visible fails, just return it and let caller check
                        logger.debug(f"Found BOQ link (visibility check failed) with selector: {xpath}")
                        return link
            except Exception as e:
                logger.debug(f"Selector {xpath} failed: {e}")
                continue

        # scroll to bottom to force lazy loads, then small wait
        try:
            await detail_page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
            await asyncio.sleep(1 + attempt)  # incremental wait
        except:
            pass

    # As a last resort, check for DirectLink_* anchors that sometimes open BOQ in a new page
    try:
        finance_links = await detail_page.query_selector_all("a[id^='DirectLink_'], a[id^='directlink_']")
        for fl in finance_links:
            try:
                text = (await fl.inner_text()).strip().upper()
                if any(word in text for word in ["FINANCE", "SUMMARY", "COMPARATIVE", "BOQ"]):
                    logger.info("Attempting to open Finance/BOQ link in new page to locate BOQ")
                    # open in new page and search there (non-blocking)
                    async with detail_page.context.expect_page() as new_pg_info:
                        await fl.click(no_wait_after=True)
                    try:
                        new_pg = await new_pg_info.value
                        await new_pg.wait_for_load_state("domcontentloaded", timeout=15000)
                        # recursively search in new page for the BOQ link
                        result = await find_boq_link(new_pg)
                        # if not found, close the temporary page
                        if not result:
                            try:
                                await new_pg.close()
                            except:
                                pass
                        return result
                    except Exception as e:
                        logger.debug(f"Opening finance link produced no usable page: {e}")
                        continue
            except:
                continue
    except:
        pass

    return None


async def handle_boq_download(detail_page, tender_id: str, initial_tender_title: str):
    """
    Download BOQ or Comparative Chart, extract bidder/award info, and map rows correctly.
    Handles:
      - Standard BOQ (item rows)
      - Comparative Chart (no item rows; bidder-level only)
    """



    boq_excel_path = DOWNLOAD_DIR / f"boq_{tender_id}.xlsx"
    
    try:
        await detail_page.wait_for_load_state("domcontentloaded")

        # 1) AOC Date extraction
        aoc_date_str = None
        aoc_section = await detail_page.query_selector("xpath=//td[contains(text(),'AOC')]")
        if aoc_section:
            date_element = await detail_page.query_selector(
                "xpath=//td[contains(text(),'Contract Date')]/following-sibling::td/b"
            )
            if date_element:
                aoc_date_raw = (await date_element.inner_text()).strip()
                aoc_date_str = normalize_date(aoc_date_raw)
                logger.info(f"Extracted AOC Date: {aoc_date_str}")

        # 2) Extract bidder ranks + awarded values + tender ref no + issuing authority
        awarded_values, tender_ref, tender_id, tender_issuing_authority, contract_value = await extract_tender_financial_details(detail_page)


        # 3) Locate BOQ / Comparative Chart link
        boq_link = await find_boq_link(detail_page)
        if not boq_link:
            logger.warning(f"No BOQ / Comparative Chart link found for {tender_id}. Storing only bidder summary.")
            
        

        async with detail_page.expect_download() as download_info:
            await boq_link.click(no_wait_after=True)
        download = await download_info.value
        await download.save_as(boq_excel_path)
        logger.info(f"BOQ downloaded to: {boq_excel_path}")
        parsed = parse_boq(boq_excel_path)
        result = merge_scraped_with_parsed(parsed, awarded_values, tender_ref, tender_id,aoc_date_str,tender_issuing_authority,contract_value)
        
        # Load existing list or create new 
        if output_file.exists(): 
            with open(output_file, "r", encoding="utf-8") as f: 
                try: 
                    data = json.load(f) 
                    if not isinstance(data, list): 
                        data = [] 
                except: 
                    data = [] 
        else: 
            data = [] 
        # Append new tender result 
        data.append(result) 
        # Write entire list back 
        with open(output_file, "w", encoding="utf-8") as f: 
            json.dump(data, f, ensure_ascii=False, indent=2) 
            logger.info(f" Saved {len(data)} tenders → {output_file}")
                        
        

        # --- Append tender result to in-memory batch and insert into DB in batches ---
        global BATCH_BUFFER

        BATCH_BUFFER.append(result)
        logger.info(f"Added tender {result.get('tender_id')} to batch buffer (size={len(BATCH_BUFFER)})")

        # Perform DB batch insert when threshold reached
        if len(BATCH_BUFFER) >= BATCH_SIZE:
            try:
                logger.info(f"Importing {len(BATCH_BUFFER)} tenders into DB...")
                await _sync_import_tenders(BATCH_BUFFER.copy())
                BATCH_BUFFER.clear()
                logger.info("Batch import successful.")
            except Exception as e:
                logger.error(f"Batch import failed: {e}")


        logger.info(f"Successfully processed data for {tender_id}.")
        boq_excel_path.unlink()

    except Exception as e:
        logger.error(f"Error processing tender {tender_id}: {e}")
        FAILED_TENDERS.append({"Tender ID": tender_id, "Tender Name": initial_tender_title, "Reason": str(e)})
    finally:
        try:
            await detail_page.close()
        except:
            pass


def merge_scraped_with_parsed(parsed_data, awarded_values, tender_ref, tender_id, aoc_date_str, tender_issuing_authority, contract_value):
    """
    Merges awarded values + tender_ref + tender_id into parsed output
    ONLY IF tender_id matches.
    """

    parsed_tid = str(parsed_data.get("tender_id", "")).strip()
    tender_id = str(tender_id).strip()

    # Only merge when tender ids match
    if parsed_tid.upper() != tender_id.upper():
        # IDs mismatch → return parsed_data unchanged
        logger.warning(f"Tender ID mismatch: parsed '{parsed_tid}' vs scraped '{tender_id}'. Skipping merge.")
        return parsed_data
    
    parsed_data["aoc_date"] = aoc_date_str or ""
    parsed_data["contract_value"] = contract_value or ""
    parsed_data["tender_reference_no"] = tender_ref or ""
    parsed_data["tender_issuing_authority"] = tender_issuing_authority or ""
    parsed_data["tender_status"] = "AOC"

    # ---  Merge buyer_rank from bidders into awarded_values ---
    if isinstance(awarded_values, dict) and awarded_values:
        bidder_rank_map = {
            str(b.get("buyer_id")).strip(): b.get("buyer_rank")
            for b in parsed_data.get("bidders", [])
            if b.get("buyer_id")
        }

        for bid_id, award_data in awarded_values.items():
            rank = bidder_rank_map.get(str(bid_id).strip())
            if rank:
                award_data["buyer_rank"] = rank

        parsed_data["awarded_values"] = awarded_values

    parsed_data['source'] = SOURCE

    return parsed_data





async def process_tender_listing(page, tender_id: str, initial_tender_title: str):
    """
    Clicks the view link, opens the detail page, and handles BOQ download.
    Uses a robust XPath selector to find the row based on the Tender ID, with a retry mechanism.
    """
    logger.info(f"Processing Tender: {tender_id} with title: {initial_tender_title}")

    safe_tender_id = tender_id.replace("'", "&apos;")
    row_xpath = f"//table[@id='tabList']//tr[contains(@id,'informal')]/td[2][normalize-space(.)='{safe_tender_id}']/parent::tr"

    tender_row = None
    
    try:
        tender_row = await page.wait_for_selector(f"xpath={row_xpath}", timeout=5000)
    except PlaywrightTimeoutError:
        logger.warning(f"Initial attempt to find row for {tender_id} failed. Attempting page refresh and retry.")
        try:
            await page.reload(wait_until="domcontentloaded")
            await page.wait_for_selector("table#tabList tbody tr.list_header", timeout=5000)
            tender_row = await page.wait_for_selector(f"xpath={row_xpath}", timeout=10000)
            logger.info(f"Row for {tender_id} found after page refresh.")
        except PlaywrightTimeoutError:
            logger.warning(f"Tender row not found after refresh via stable ID selector for {tender_id}. Skipping.")
            return

    view_link = await tender_row.query_selector("td:last-child a[id^='view']")
    
    if not view_link:
        logger.warning(f"'View Tender Status' link not found inside row for {tender_id}. Skipping.")
        return

    try:
        logger.info(f"Step 1/3: Clicking 'View Tender Status' link for {tender_id} (Navigating main page)...")
        async with page.expect_navigation(wait_until="domcontentloaded"):
            await view_link.click()
        
        await page.wait_for_selector("a#DirectLink_0", timeout=15000)
        logger.info("Found DirectLink_0. Ready to open detail page.")

        direct_link = await page.query_selector("a#DirectLink_0")
        if not direct_link:
            logger.warning(f"DirectLink_0 (to final detail page) not found for {tender_id}. Skipping BOQ download.")
            back_link = await page.wait_for_selector("a#PageLink_17", timeout=5000)
            async with page.expect_navigation(wait_until="domcontentloaded"):
                 await back_link.click()
            await page.wait_for_selector("table#tabList tbody tr.list_header", timeout=10000)
            return

        logger.info("Step 2/3: Opening detail popup...")
        async with page.context.expect_page() as popup_info:
            await direct_link.click()
        detail_page = await popup_info.value

        await detail_page.wait_for_load_state("domcontentloaded", timeout=30000)
        logger.info(f"Detail popup opened successfully for {tender_id}.")

        await handle_boq_download(detail_page, tender_id, initial_tender_title)
        
        logger.info(f"Attempting to return to search results for {tender_id} using 'Back' link.")

        # ********** FIXED BACK BUTTON SECTION **********
        await page.bring_to_front()
        back_locator = page.locator("a#PageLink_17")
        await back_locator.wait_for(state="visible", timeout=10000)

        async with page.expect_navigation(wait_until="load"):
            await back_locator.click(force=True)

        await page.wait_for_selector("table#tabList tbody tr.list_header", timeout=15000)
        logger.info(f"Successfully returned to search results for {tender_id}.")
        # ********** END FIX **********

    except PlaywrightTimeoutError as e:
        logger.warning(f"Timeout during navigation or status processing for {tender_id}: {e}. Attempting recovery.")
        try:
             await page.goto(URL, timeout=30000)
             await page.select_option("select#tenderStatus", value="6")
             await page.click("input[type='submit']")
             await page.wait_for_selector("table#tabList tbody tr.list_header", timeout=10000)
             logger.info("Successfully reset page context via re-search after timeout.")
        except:
             logger.error(f"Failed to perform hard reset after timeout for {tender_id}.")
        
    except Exception as e:
        logger.error(f"An unexpected error occurred during detail processing for {tender_id}: {e}. Skipping to next tender.")


async def fill_form_and_search(page, from_date: str, to_date: str, max_retries=5):
    # Select Tender Status = AOC
    await page.select_option("#tenderStatus", value="6")

    # Remove readonly & set From/To dates
    await page.evaluate(
    """
    ({ fromDate, toDate }) => {
        const f = document.querySelector('#fromDate');
        const t = document.querySelector('#toDate');

        if (f) {
            f.removeAttribute('readonly');
            f.value = fromDate;
            f.dispatchEvent(new Event('input', { bubbles: true }));
            f.dispatchEvent(new Event('change', { bubbles: true }));
        }

        if (t) {
            t.removeAttribute('readonly');
            t.value = toDate;
            t.dispatchEvent(new Event('input', { bubbles: true }));
            t.dispatchEvent(new Event('change', { bubbles: true }));
        }
    }
    """,
    {"fromDate": from_date, "toDate": to_date}
)


    await page.wait_for_timeout(500)

    # Solve CAPTCHA + submit
    for attempt in range(1, max_retries + 1):
        logger.info(f"Search attempt {attempt}/{max_retries}")

        await solve_captcha(page)
        await page.wait_for_timeout(600)

        async with page.expect_navigation(wait_until="domcontentloaded"):
            await page.click("input[type='submit']")

        await page.wait_for_timeout(1400)

        if await is_invalid_captcha(page):
            logger.warning("Invalid CAPTCHA. Refreshing and retrying...")
            refresh_btn = await page.query_selector("#captcha, button#captcha, #captchaRefresh")
            if refresh_btn:
                await refresh_btn.click()
            await page.wait_for_timeout(1000)
            continue

        try:
            await page.wait_for_selector("table#tabList tbody tr.list_header", timeout=6000)
            logger.info("Search successful. Results loaded.")
            return True
        except:
            logger.warning("Results not visible yet. Retrying...")

    logger.error("Failed to submit search after max retries.")
    return False



async def search_and_process_aoc_tenders(page, from_date="01/10/2025", to_date="11/11/2025", max_retries=MAX_RETRY):
    current_page = 1
    processed_count = 0

    logger.info(f"Opening: {URL}")
    await page.goto(URL, timeout=30000)
    await page.wait_for_load_state("domcontentloaded")

    # Apply filters + CAPTCHA + search
    ok = await fill_form_and_search(page, from_date, to_date, max_retries=max_retries)
    if not ok:
        logger.error("Search could not be executed. Stopping.")
        return

    while True:
        logger.info(f"--- Processing page {current_page} ---")

        try:
            await page.wait_for_selector("table#tabList tbody tr.list_header", timeout=10000)
        except:
            logger.info("Listing not found. Stopping.")
            break

        rows = await page.query_selector_all("table#tabList tr[id^='informal']")
        if not rows:
            logger.info("No rows in this page. Stopping.")
            break

        tender_data_on_page = []
        for row in rows:
            tid_el = await row.query_selector("td:nth-child(2)")
            title_el = await row.query_selector("td:nth-child(3)")

            tender_id = (await tid_el.inner_text()).strip() if tid_el else ""
            raw_title = (await title_el.inner_text()).strip() if title_el else ""
            title = clean_tender_title(raw_title)

            if tender_id:
                tender_data_on_page.append({"id": tender_id, "title": title})

        for t in tender_data_on_page:
            await process_tender_listing(page, t["id"], t["title"])
            processed_count += 1
            await asyncio.sleep(random.uniform(MIN_DELAY, MAX_DELAY))

        next_btn = await page.query_selector("a#loadNext")
        if next_btn and await next_btn.is_visible():
            async with page.expect_navigation(wait_until="networkidle"):
                await next_btn.click()
            current_page += 1
        else:
            logger.info("Pagination finished.")
            break

    logger.info(f"Processing complete. {processed_count} tenders handled.")


async def main():
    # 0. Load already processed tenders from CSV to prevent duplicates
    
    # 1. Start Playwright
    async with async_playwright() as p:
        # NOTE: HEADLESS=False is recommended for debugging CAPTCHA and navigation issues.
        browser = await p.chromium.launch(headless=HEADLESS) 
        context = await browser.new_context(accept_downloads=True)
        page = await context.new_page()
        
        # 2. Start the new AOC search and processing workflow
        await search_and_process_aoc_tenders(
            page,
            from_date="05/11/2025",   # format must be dd/MM/yyyy
            to_date="05/11/2025"
        )

        # 3. Final cleanup and logging
        if total_rows_saved == 0:
            logger.warning("No tender data collected or saved.")
        else:
             logger.info(f"Script finished. Total {total_rows_saved} rows saved to {OUTPUT_CSV_FILE.name}.")
             
        if FAILED_TENDERS:
            try:
                df_failed = pd.DataFrame(FAILED_TENDERS)
                df_failed.to_csv(FAILED_TENDERS_FILE, index=False, encoding='utf-8')
                logger.info(f"{len(FAILED_TENDERS)} failed tenders saved to {FAILED_TENDERS_FILE.name}")
            except Exception as e:
                logger.error(f"Failed to save failed tenders list: {e}")
                
        await asyncio.sleep(2)
        await browser.close()
        logger.info("Browser closed.")


if __name__ == "__main__":
    asyncio.run(main())