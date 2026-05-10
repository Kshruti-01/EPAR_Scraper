"""
EPAR Capabilities Scraper
HOW TO RUN:
    pip install playwright openpyxl
    playwright install chromium
    python scraper.py
"""

import json
import csv
import time
import os
from playwright.sync_api import sync_playwright
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

# ─────────────────────────────────────────────────────────────
# SETTINGS  (change these if needed)
# ─────────────────────────────────────────────────────────────
BASE_URL = "https://eparcatalog.app.lhtcloud.com/eparcatalog/dashboard"
TOTAL_PAGES  = 139
PROGRESS_FILE = "progress.json"   # saves which pages are done
OUTPUT_EXCEL = "epar_data.xlsx"
OUTPUT_CSV  = "epar_data.csv"
WAIT_BETWEEN_PAGES = 1.5           # seconds — be polite to the server


# ─────────────────────────────────────────────────────────────
# PROGRESS SAVE / LOAD
# Lets you stop the script and continue later without losing data
# ─────────────────────────────────────────────────────────────

def load_progress():
    """Load saved progress from file. Returns dict with pages done and all records."""
    if os.path.exists(PROGRESS_FILE):
        with open(PROGRESS_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    # Fresh start
    return {"completed_pages": [], "records": []}


def save_progress(progress):
    """Save current progress to file so we can resume if interrupted."""
    with open(PROGRESS_FILE, "w", encoding="utf-8") as f:
        json.dump(progress, f, ensure_ascii=False, indent=2)


# ─────────────────────────────────────────────────────────────
# STEP 1: Scrape a single list page (e.g. page 1 of 139)
# Returns a list of rows, each row is a dict with basic info
# + the URL to the detail page
# ─────────────────────────────────────────────────────────────

def scrape_list_page(page, page_number):
    """
    Opens one list page, reads the table rows.
    Each row gives: Part Number, Engine Type, Part Description,
                    Section, ATA Chapter, Facility, Status, and
                    the detail page URL.
    """
    url = f"{BASE_URL}?page={page_number}"
    print(f"Opening list page {page_number}: {url}")

    page.goto(url, wait_until="networkidle", timeout=30000)

    # Wait for the data table to appear
    try:
        page.wait_for_selector("table tbody tr", timeout=20000)
    except Exception:
        print(f"No table found on page {page_number}")
        return []

    rows = page.query_selector_all("table tbody tr")
    results = []

    for row in rows:
        cells = row.query_selector_all("td")
        if len(cells) < 6:
            continue  # skip incomplete rows

        # Read text from each column
        col_text = [cell.inner_text().strip() for cell in cells]

        # Get the link to the detail page
        link = row.query_selector("a")
        detail_url = ""
        if link:
            href = link.get_attribute("href") or ""
            if href.startswith("http"):
                detail_url = href
            else:
                detail_url = "https://eparcatalog.app.lhtcloud.com" + href

        results.append({
            "Part Number": col_text[0] if len(col_text) > 0 else "",
            "Engine Type": col_text[1] if len(col_text) > 1 else "",
            "Part Description": col_text[2] if len(col_text) > 2 else "",
            "Section":  col_text[3] if len(col_text) > 3 else "",
            "ATA Chapter": col_text[4] if len(col_text) > 4 else "",
            "Facility": col_text[5] if len(col_text) > 5 else "",
            "Status": col_text[6] if len(col_text) > 6 else "",
            "Detail URL": detail_url,
        })

    print(f"Found {len(results)} rows on page {page_number}")
    return results


# ─────────────────────────────────────────────────────────────
# STEP 2: Scrape the detail page for one part
# Returns extra info: TAT, Minimum Qty, Place of Repair,
# and all Repair Packages (Test, Repair, Overhaul etc.)
# ─────────────────────────────────────────────────────────────

def scrape_detail_page(page, url):
    """
    Opens a detail page and extracts:
    - Estimated TAT (turnaround time)
    - Minimum Quantity
    - Place of Repair
    - All Repair Packages (each package: description, LHT code, repair type, price)
    """
    if not url:
        return {}  # nothing to scrape

    try:
        page.goto(url, wait_until="networkidle", timeout=30000)
    except Exception as e:
        print(f" Failed to load detail page: {url}  ({e})")
        return {"Scrape Error": str(e)}

    detail = {}

    # ── Get Estimated TAT ─────────────────────────────────────
    # Look for text that says "X calendar days"
    tat = page.evaluate("""() => {
        for (const el of document.querySelectorAll('*')) {
            if (el.children.length === 0 && el.innerText &&
                el.innerText.includes('calendar days')) {
                return el.innerText.trim();
            }
        }
        return '';
    }""")
    if tat:
        detail["Estimated TAT"] = tat

    # ── Get Minimum Quantity ──────────────────────────────────
    # Look for text like "1 ea" or "2 ea"
    min_qty = page.evaluate("""() => {
        for (const el of document.querySelectorAll('*')) {
            if (el.children.length === 0 && el.innerText &&
                /^\\d+\\s*ea$/.test(el.innerText.trim())) {
                return el.innerText.trim();
            }
        }
        return '';
    }""")
    if min_qty:
        detail["Minimum Quantity"] = min_qty

    # ── Get Place of Repair ───────────────────────────────────
    # Look for the "Place of Repair" label and grab text next to it
    place = page.evaluate("""() => {
        const els = Array.from(document.querySelectorAll('*'));
        for (let i = 0; i < els.length; i++) {
            if (els[i].innerText && els[i].innerText.trim() === 'Place of Repair') {
                // Check next sibling or child for value
                const next = els[i].nextElementSibling;
                if (next) return next.innerText.trim();
            }
        }
        return '';
    }""")
    if place:
        detail["Place of Repair"] = place

    # ── Get Repair Packages Table ─────────────────────────────
    # The table has columns: Repair Description | LHT Code | Repair Type | Price per ea
    repair_packages = page.evaluate("""() => {
        const packages = [];
        const tables = document.querySelectorAll('table');
        for (const table of tables) {
            // Get column headers
            const headers = Array.from(table.querySelectorAll('thead th, thead td'))
                                 .map(h => h.innerText.trim());
            // Get each data row
            const rows = table.querySelectorAll('tbody tr');
            for (const row of rows) {
                const cells = Array.from(row.querySelectorAll('td'))
                                   .map(c => c.innerText.trim());
                if (cells.length === 0) continue;

                const pkg = {};
                headers.forEach((header, i) => {
                    if (header) pkg[header] = cells[i] || '';
                });
                // If no headers matched, just use column numbers
                if (Object.keys(pkg).length === 0) {
                    cells.forEach((c, i) => pkg['Col ' + (i+1)] = c);
                }
                packages.push(pkg);
            }
        }
        return packages;
    }""")

    # Flatten each repair package into individual columns
    # e.g. "Repair Pkg 1 - LHT Code", "Repair Pkg 1 - Price per ea", etc.
    if repair_packages:
        detail["Repair Package Count"] = len(repair_packages)
        for i, pkg in enumerate(repair_packages, start=1):
            for key, value in pkg.items():
                detail[f"Repair Pkg {i} - {key}"] = value

    return detail


# ─────────────────────────────────────────────────────────────
# STEP 3: Save results to Excel
# ─────────────────────────────────────────────────────────────

def save_to_excel(records, filepath):
    """Creates a nicely formatted Excel file from all scraped records."""
    wb = Workbook()
    ws = wb.active
    ws.title = "EPAR Data"

    if not records:
        print("No records to save!")
        return

    # Define column order — priority columns first, then any extras
    priority = [
        "Part Number", "Engine Type", "Part Description", "Section",
        "ATA Chapter", "Facility", "Status", "Estimated TAT",
        "Minimum Quantity", "Place of Repair", "Repair Package Count",
        "Detail URL", "Scrape Error"
    ]

    # Collect all unique column names across all records
    all_columns = list(priority)
    for record in records:
        for col in record.keys():
            if col not in all_columns:
                all_columns.append(col)

    # ── Write header row ──────────────────────────────────────
    header_font = Font(bold=True, color="FFFFFF", name="Arial", size=10)
    header_fill = PatternFill("solid", start_color="1F3864")  # dark blue
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for col_idx, col_name in enumerate(all_columns, start=1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.font   = cell.font = header_font
        cell.fill   = header_fill
        cell.alignment = header_align

    ws.row_dimensions[1].height = 28

    # ── Write data rows ───────────────────────────────────────
    data_font  = Font(name="Arial", size=9)
    alt_fill   = PatternFill("solid", start_color="EEF2FF")  # light blue alternating
    data_align = Alignment(horizontal="left", vertical="top", wrap_text=True)

    for row_idx, record in enumerate(records, start=2):
        for col_idx, col_name in enumerate(all_columns, start=1):
            value = record.get(col_name, "")
            cell  = ws.cell(row=row_idx, column=col_idx, value=str(value) if value else "")
            cell.font      = data_font
            cell.alignment = data_align
            if row_idx % 2 == 0:
                cell.fill = alt_fill

    # ── Column widths ─────────────────────────────────────────
    widths = {
        "Part Number": 24, "Engine Type": 14, "Part Description": 36,
        "Section": 14, "ATA Chapter": 13, "Facility": 10,
        "Status": 10, "Estimated TAT": 18, "Minimum Quantity": 16,
        "Place of Repair": 16, "Repair Package Count": 10,
        "Detail URL": 55, "Scrape Error": 30,
    }
    for col_idx, col_name in enumerate(all_columns, start=1):
        from openpyxl.utils import get_column_letter
        letter = get_column_letter(col_idx)
        ws.column_dimensions[letter].width = widths.get(col_name, 22)

    ws.freeze_panes = "A2"  # freeze header row when scrolling

    wb.save(filepath)
    print(f"\nExcel saved → {filepath}  ({len(records)} records, {len(all_columns)} columns)")


# ─────────────────────────────────────────────────────────────
# STEP 4: Save results to CSV (backup)
# ─────────────────────────────────────────────────────────────

def save_to_csv(records, filepath):
    """Saves all records to a CSV file as a plain-text backup."""
    if not records:
        return

    # Collect all column names
    all_columns = []
    seen = set()
    for record in records:
        for col in record.keys():
            if col not in seen:
                all_columns.append(col)
                seen.add(col)

    with open(filepath, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=all_columns, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(records)

    print(f"CSV saved  → {filepath}")


# ─────────────────────────────────────────────────────────────
# MAIN: Ties everything together
# ─────────────────────────────────────────────────────────────

def main():
    print("=" * 55)
    print("  EPAR Capabilities Scraper")
    print("=" * 55)

    # Load any previous progress
    progress = load_progress()
    completed_pages = set(progress["completed_pages"])
    all_records     = progress["records"]

    print(f"  Already done: {len(completed_pages)} pages | {len(all_records)} records saved\n")

    with sync_playwright() as pw:
        # Launch a real (but hidden) Chrome browser
        browser = pw.chromium.launch(
            headless=True,
            args=["--no-sandbox"]
        )
        page = browser.new_page(
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                       "AppleWebKit/537.36 (KHTML, like Gecko) "
                       "Chrome/124.0.0.0 Safari/537.36"
        )

        # Loop through every list page (1 to 139)
        for page_number in range(1, TOTAL_PAGES + 1):

            # Skip pages we already finished
            if page_number in completed_pages:
                print(f"Page {page_number}/{TOTAL_PAGES}: already done, skipping.")
                continue

            print(f"\nPage {page_number}/{TOTAL_PAGES}")
            print("-" * 40)

            # ── Scrape the list page ──────────────────────────
            list_rows = scrape_list_page(page, page_number)

            if not list_rows:
                # Mark as done even if empty to avoid retrying blank pages
                completed_pages.add(page_number)
                progress["completed_pages"].append(page_number)
                save_progress(progress)
                continue

            # ── For each row, visit its detail page ──────────
            for i, row in enumerate(list_rows, start=1):
                detail_url = row.get("Detail URL", "")
                part_num   = row.get("Part Number", "?")

                print(f"[{i}/{len(list_rows)}] {part_num} → detail page…")

                detail_data = scrape_detail_page(page, detail_url)

                # Merge list data + detail data into one record
                full_record = {**row, **detail_data}
                all_records.append(full_record)

                time.sleep(0.5)  # small pause between detail pages

            # ── Save progress after each list page ────────────
            completed_pages.add(page_number)
            progress["completed_pages"].append(page_number)
            progress["records"] = all_records
            save_progress(progress)

            print(f"Page {page_number} complete. Total records so far: {len(all_records)}")

            time.sleep(WAIT_BETWEEN_PAGES)  # pause before next list page

        browser.close()

    # ── Export final results ──────────────────────────────────
    print("\n" + "=" * 55)
    print(f"  Scraping complete! Total records: {len(all_records)}")
    print("=" * 55)

    save_to_excel(all_records, OUTPUT_EXCEL)
    save_to_csv(all_records, OUTPUT_CSV)

    print("\nDone! files are ready:")
    print(f"{OUTPUT_EXCEL}")
    print(f"{OUTPUT_CSV}")


if __name__ == "__main__":
    main()
