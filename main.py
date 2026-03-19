"""
╔══════════════════════════════════════════════════════════════╗
║         Google Maps Business Scraper — Fixed v3              ║
║  Scrapes: Name, Phone, Website, Rating, Reviews, Address     ║
╚══════════════════════════════════════════════════════════════╝

DEPENDENCIES:
    pip install playwright pandas openpyxl
    playwright install chromium

RUN:
    python google_maps_scraper.py
"""

import time
import csv
import os
import re
import pandas as pd
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeout


# ──────────────────────────────────────────────────────────────
#  ✅ CONFIG — Edit these before running
# ──────────────────────────────────────────────────────────────
SEARCH_QUERY      = "clothing stores in San Diego California USA"
OUTPUT_CSV        = "scraped_businesses.csv"
OUTPUT_EXCEL      = "scraped_businesses.xlsx"
MAX_RESULTS       = 50        # 0 = scrape all found
ONLY_WITH_WEBSITE = True      # True = skip businesses with no website
HEADLESS          = False     # False = visible browser | True = hidden
SCROLL_TIMES      = 15        # More = more results loaded
WAIT_BETWEEN      = 3.0       # Seconds to wait after clicking each listing
# ──────────────────────────────────────────────────────────────


def print_banner():
    print("=" * 60)
    print("   Google Maps Business Scraper")
    print(f"   Search : {SEARCH_QUERY}")
    print(f"   Max    : {MAX_RESULTS if MAX_RESULTS else 'Unlimited'}")
    print(f"   Filter : {'Website required' if ONLY_WITH_WEBSITE else 'All businesses'}")
    print("=" * 60)


def dismiss_popups(page):
    """Dismiss cookie consent or any popup dialogs."""
    popup_buttons = [
        'button:has-text("Accept all")',
        'button:has-text("Accept All")',
        'button:has-text("Agree")',
        'button:has-text("I agree")',
        'button:has-text("Reject all")',
        'button[aria-label="Accept all"]',
        'form:has-text("Before you continue") button:first-child',
    ]
    for selector in popup_buttons:
        try:
            btn = page.locator(selector).first
            if btn.is_visible(timeout=1500):
                btn.click()
                print("    ↳ Dismissed popup")
                time.sleep(1)
                return
        except:
            pass


def find_search_box(page):
    """Try multiple selectors to find the Google Maps search input."""
    selectors = [
        'input#searchboxinput',
        'input[name="q"]',
        'input[aria-label*="Search"]',
        'input[aria-label*="search"]',
        'input[placeholder*="Search"]',
        'input[placeholder*="search"]',
        '#searchboxinput',
        'input.searchboxinput',
    ]
    for sel in selectors:
        try:
            el = page.locator(sel).first
            if el.is_visible(timeout=3000):
                print(f"    ↳ Search box found via: {sel}")
                return el
        except:
            continue
    raise Exception("Could not find search box.")


def scroll_to_load_results(page):
    """Scroll the left panel to load more listings."""
    print(f"[*] Scrolling to load results ({SCROLL_TIMES}x) ...")
    try:
        panel = page.locator('div[role="feed"]').first
        panel.wait_for(timeout=8000)
        for _ in range(SCROLL_TIMES):
            panel.evaluate("el => el.scrollBy(0, 1000)")
            time.sleep(1.0)
            try:
                if page.locator('text="You\'ve reached the end of the list"').count() > 0:
                    print("    ↳ Reached end of list.")
                    break
            except:
                pass
    except Exception as e:
        print(f"    ↳ Fallback scroll: {e}")
        for _ in range(SCROLL_TIMES):
            page.keyboard.press("End")
            time.sleep(1.0)


def get_text_safe(page, selectors, timeout=2000):
    """Try multiple selectors, return first found non-empty text."""
    if isinstance(selectors, str):
        selectors = [selectors]
    for sel in selectors:
        try:
            el = page.locator(sel).first
            el.wait_for(timeout=timeout)
            text = el.inner_text().strip()
            if text:
                return text
        except:
            pass
    return ""


def get_attr_safe(page, selectors, attr, timeout=2000):
    """Try multiple selectors, return first found attribute value."""
    if isinstance(selectors, str):
        selectors = [selectors]
    for sel in selectors:
        try:
            el = page.locator(sel).first
            el.wait_for(timeout=timeout)
            val = el.get_attribute(attr)
            if val:
                return val
        except:
            pass
    return ""


def extract_business_data(page):
    """Extract all business details from the open side panel."""
    data = {
        "Business Name": "",
        "Phone":         "",
        "Website":       "",
        "Rating":        "",
        "Review Count":  "",
        "Address":       "",
        "Category":      "",
        "Hours":         "",
    }

    # Business Name
    data["Business Name"] = get_text_safe(page, [
        'h1.DUwDvf',
        'h1[class*="fontHeadline"]',
        'h1[class*="DUwDvf"]',
        'h1',
    ])

    # Rating
    rating_raw = get_text_safe(page, [
        'div.F7nice span[aria-hidden="true"]',
        'span[aria-hidden="true"]',
        'div[class*="F7nice"] span',
    ])
    if rating_raw:
        match = re.search(r'\d+\.?\d*', rating_raw)
        if match:
            data["Rating"] = match.group()

    # Review Count
    reviews_raw = get_text_safe(page, [
        'div.F7nice span[aria-label*="review"]',
        'button[jsaction*="moreReviews"]',
        'span[aria-label*="review"]',
    ])
    numbers = re.findall(r'[\d,]+', reviews_raw)
    if numbers:
        data["Review Count"] = numbers[0].replace(",", "")

    # Website
    data["Website"] = get_attr_safe(page, [
        'a[data-item-id="authority"]',
        'a[aria-label*="website" i]',
        'a[href*="http"][data-item-id*="authority"]',
    ], "href")

    # Phone
    phone = get_text_safe(page, [
        'button[data-item-id*="phone"] div.Io6YTe',
        'button[data-item-id*="phone"] div.rogA2c div',
        '[data-tooltip="Copy phone number"]',
        'span[aria-label*="phone" i]',
    ])
    if phone:
        data["Phone"] = re.sub(r'[^\d\s\+\(\)\-]', '', phone).strip()

    # Address
    data["Address"] = get_text_safe(page, [
        'button[data-item-id="address"] div.Io6YTe',
        'button[data-item-id="address"] div.rogA2c div',
        '[data-item-id="address"]',
    ])

    # Category
    data["Category"] = get_text_safe(page, [
        'button.DkEaL',
        'span.mgr77e',
    ])

    # Hours
    data["Hours"] = get_text_safe(page, [
        'div[jsaction*="openhours"] span.ZDu9vd span span',
        'span.oMl5Pd',
    ])

    return data


def save_csv(rows, filepath):
    if not rows:
        return
    fieldnames = [
        "Business Name", "Phone", "Website", "Rating",
        "Review Count", "Address", "Category", "Hours"
    ]
    file_exists = os.path.exists(filepath)
    with open(filepath, "a", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        if not file_exists:
            writer.writeheader()
        writer.writerows(rows)


def save_excel(all_results, filepath):
    if not all_results:
        return
    df = pd.DataFrame(all_results)
    with pd.ExcelWriter(filepath, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Businesses")
        ws = writer.sheets["Businesses"]
        for col in ws.columns:
            max_len = max(len(str(cell.value or "")) for cell in col)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 60)
    print(f"[✓] Excel → {filepath}")


def scrape():
    print_banner()
    all_results  = []
    skipped      = 0
    errors       = 0
    batch_buffer = []

    with sync_playwright() as p:
        browser = p.chromium.launch(
            headless=HEADLESS,
            args=["--start-maximized", "--disable-blink-features=AutomationControlled"]
        )
        context = browser.new_context(
            viewport={"width": 1400, "height": 900},
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/122.0.0.0 Safari/537.36"
            ),
        )
        page = context.new_page()

        # ── 1. Open Google Maps ───────────────────────────────────────────
        # ✅ FIX: Use "domcontentloaded" instead of "networkidle"
        #         Google Maps never reaches networkidle — it always times out.
        print("\n[1] Opening Google Maps ...")
        page.goto(
            "https://www.google.com/maps",
            wait_until="domcontentloaded",   # ← KEY FIX
            timeout=60000
        )
        time.sleep(4)   # give extra time for JS to render

        # ── 2. Dismiss popups ─────────────────────────────────────────────
        dismiss_popups(page)
        time.sleep(1)

        # ── 3. Search ─────────────────────────────────────────────────────
        print(f"[2] Searching: {SEARCH_QUERY}")
        try:
            search_box = find_search_box(page)
            search_box.click(timeout=10000)
            time.sleep(0.5)
            search_box.fill("")
            search_box.type(SEARCH_QUERY, delay=50)
            time.sleep(0.5)
            page.keyboard.press("Enter")
            time.sleep(4)
        except Exception as e:
            print(f"    ↳ Search box failed ({e}), using direct URL ...")
            encoded = SEARCH_QUERY.replace(" ", "+")
            page.goto(
                f"https://www.google.com/maps/search/{encoded}",
                wait_until="domcontentloaded",   # ← KEY FIX here too
                timeout=60000
            )
            time.sleep(4)
            dismiss_popups(page)
            time.sleep(2)

        # ── 4. Scroll to load listings ────────────────────────────────────
        scroll_to_load_results(page)

        # ── 5. Collect listing links ──────────────────────────────────────
        listings = []
        for sel in ['a.hfpxzc', 'a[href*="/maps/place/"]', 'div[role="feed"] a[aria-label]']:
            listings = page.locator(sel).all()
            if listings:
                print(f"    ↳ Listings found via: {sel}")
                break

        total = len(listings)
        print(f"\n[3] Found {total} businesses")

        if MAX_RESULTS and total > MAX_RESULTS:
            listings = listings[:MAX_RESULTS]
            total = MAX_RESULTS
            print(f"    ↳ Capped at {MAX_RESULTS}")

        print(f"\n[4] Scraping data ...\n{'-'*60}")

        # ── 6. Loop through each business ─────────────────────────────────
        for i, listing in enumerate(listings, start=1):
            try:
                label = listing.get_attribute("aria-label") or f"Business #{i}"
                print(f"[{i}/{total}] {label[:55]}")

                listing.scroll_into_view_if_needed()
                listing.click()
                time.sleep(WAIT_BETWEEN)

                data = extract_business_data(page)

                if ONLY_WITH_WEBSITE and not data["Website"]:
                    print("         ↳ ⚠ Skipped (no website)")
                    skipped += 1
                    continue

                all_results.append(data)
                batch_buffer.append(data)

                print(f"         ✓ Name    : {data['Business Name']}")
                print(f"           Phone   : {data['Phone'] or '—'}")
                print(f"           Website : {data['Website'][:55] if data['Website'] else '—'}")
                print(f"           Rating  : {data['Rating']} ★  ({data['Review Count']} reviews)")
                print()

                if len(batch_buffer) >= 5:
                    save_csv(batch_buffer, OUTPUT_CSV)
                    batch_buffer = []

            except PlaywrightTimeout:
                print("         ✗ Timeout — skipping")
                errors += 1
            except Exception as e:
                print(f"         ✗ Error: {e}")
                errors += 1

        if batch_buffer:
            save_csv(batch_buffer, OUTPUT_CSV)

        browser.close()

    save_excel(all_results, OUTPUT_EXCEL)

    print("\n" + "=" * 60)
    print("   ✅ DONE")
    print(f"   Scraped  : {len(all_results)} businesses")
    print(f"   Skipped  : {skipped}  (no website)")
    print(f"   Errors   : {errors}")
    print(f"   CSV   → {OUTPUT_CSV}")
    print(f"   Excel → {OUTPUT_EXCEL}")
    print("=" * 60)


if __name__ == "__main__":
    scrape()