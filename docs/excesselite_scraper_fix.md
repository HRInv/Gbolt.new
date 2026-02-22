# ExcessElite Scraper Fix Recommendations

Your current scraper misses data because it:

1. Uses broad `except:` blocks that hide failures.
2. Relies on one-pass, first-match `elif` logic for link categories.
3. Uses brittle regex against `document.body.innerText`.
4. Clicks downloads while still extracting data (can trigger navigation/stale state).
5. Doesn't wait on specific page elements, only `sleep()`.

## Recommended approach

- Use `WebDriverWait` + explicit selectors for page readiness.
- Build a link classifier that can collect **multiple links per field** (then join with `" | "` in Excel).
- Parse **label/value** data from DOM (not only regex on whole page text).
- Avoid silent failures: log exceptions per county with traceback.
- Keep a persistent checkpoint CSV/XLSX after each county so partial work is never lost.

## Refactored example

```python
import os
import re
import time
import datetime as dt
import traceback
import pandas as pd

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException
from webdriver_manager.chrome import ChromeDriverManager

BASE_ROOT = os.path.join(os.path.expanduser("~"), "Downloads", "Excess_Elite_Nationwide")
TARGET_STATES = {
    "California", "Texas", "Florida", "New York", "Pennsylvania",
    "Ohio", "Illinois", "Georgia", "North Carolina", "Michigan"
}

FIELD_ORDER = [
    "State", "County", "Foreclosure Info", "Auction Calendar", "Claim Instructions",
    "Property Appraiser", "Clerk of Court", "Tax Bill Search", "Recorder Search",
    "Case Search", "Tax Deed Portal", "Population", "Sales Frequency",
    "Email County Instructions", "Date Scraped"
]

# Each category can store MULTIPLE URLs
LINK_RULES = {
    "Foreclosure Info": ["foreclosure", "foreclosurebidslist"],
    "Property Appraiser": ["assessor", "appraiser", "tax-assessment"],
    "Clerk of Court": ["clerk", "courts", "court"],
    "Tax Bill Search": ["propertytax", "tax bill", "tax.html"],
    "Recorder Search": ["recorder", "parcel", "qpublic", "parcel_viewer"],
    "Case Search": ["case search", "eportal", "peachcourt", "docket"],
    "Tax Deed Portal": ["tax deed", "tax-defaulted", "bid4assets", "tax sale", "tax-sales"]
}

LABEL_PATTERNS = {
    "Auction Calendar": [r"Auction Calendar\s*:?(.*)"],
    "Claim Instructions": [r"Claim Instructions\s*:?(.*)"],
    "Population": [r"Population\s*:?(.*)"],
    "Sales Frequency": [r"How Often Sales Occur\s*:?(.*)"],
    "Email County Instructions": [r"If You Need To Email County For List\s*:?(.*)"]
}


def get_driver():
    options = webdriver.ChromeOptions()
    options.add_argument("--start-maximized")
    options.add_experimental_option("prefs", {
        "download.prompt_for_download": False,
        "directory_upgrade": True,
    })
    return webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)


def wait_for_page(driver, timeout=15):
    WebDriverWait(driver, timeout).until(
        lambda d: d.execute_script("return document.readyState") == "complete"
    )


def normalize_text(s: str) -> str:
    return re.sub(r"\s+", " ", (s or "").strip())


def extract_label_values(page_text: str) -> dict:
    out = {}
    for field, patterns in LABEL_PATTERNS.items():
        val = "N/A"
        for p in patterns:
            m = re.search(p, page_text, flags=re.IGNORECASE)
            if m:
                candidate = normalize_text(m.group(1).split("\n")[0])
                if candidate:
                    val = candidate
                    break
        out[field] = val
    return out


def classify_links(all_links):
    buckets = {k: [] for k in LINK_RULES.keys()}

    for link in all_links:
        href = (link.get("href") or "").strip()
        text = normalize_text(link.get("text") or "")
        blob = f"{href.lower()} {text.lower()}"

        if not href.startswith("http"):
            continue
        if "excesselite.com" in href:
            # keep internal links out of destination fields
            continue

        for field, keywords in LINK_RULES.items():
            if any(k in blob for k in keywords):
                buckets[field].append(href)

    # dedupe, preserve order
    for field in buckets:
        seen = set()
        deduped = []
        for u in buckets[field]:
            if u not in seen:
                seen.add(u)
                deduped.append(u)
        buckets[field] = " | ".join(deduped) if deduped else "N/A"

    return buckets


def get_county_name(driver, url):
    # Prefer H1 when available
    h1s = driver.find_elements(By.TAG_NAME, "h1")
    if h1s:
        txt = normalize_text(h1s[0].text)
        if txt and "excess" not in txt.lower():
            return txt

    title = normalize_text(driver.title)
    if "|" in title:
        left = normalize_text(title.split("|")[0])
        if left:
            return left

    return url.rstrip("/").split("/")[-1]


def scrape_county(driver, state_name, county_url, today_str):
    driver.get(county_url)
    wait_for_page(driver)

    # Wait for body and links to appear
    WebDriverWait(driver, 10).until(EC.presence_of_element_located((By.TAG_NAME, "body")))

    county_name = get_county_name(driver, county_url)
    page_text = driver.find_element(By.TAG_NAME, "body").text

    all_links = driver.execute_script("""
        return Array.from(document.querySelectorAll('a'))
            .map(a => ({ text: (a.innerText || '').trim(), href: (a.href || '').trim() }));
    """)

    row = {k: "N/A" for k in FIELD_ORDER}
    row["State"] = state_name
    row["County"] = county_name
    row["Date Scraped"] = today_str

    row.update(extract_label_values(page_text))
    row.update(classify_links(all_links))

    return row


def save_checkpoint(rows, state_folder, state_name, today_str):
    df = pd.DataFrame(rows, columns=FIELD_ORDER)
    out = os.path.join(state_folder, f"{state_name}_Full_Data_{today_str}.xlsx")
    df.to_excel(out, index=False)


def run_full_data_scrape():
    driver = get_driver()
    wait = WebDriverWait(driver, 20)
    today_str = dt.datetime.now().strftime("%Y-%m-%d")

    try:
        driver.get("https://excesselite.com/login")
        print("[ACTION] Log in manually, then navigate to Nation Listing.")
        input("[ACTION] Press ENTER once Nation Listing is visible... ")
        wait_for_page(driver)

        # Gather board links
        board_anchors = driver.find_elements(By.CSS_SELECTOR, "a[href*='/boards/']")
        state_queue = []
        for a in board_anchors:
            name = normalize_text(a.text.split("\n")[0])
            href = a.get_attribute("href")
            if name in TARGET_STATES and href:
                state_queue.append((name, href))

        # dedupe preserve order
        seen = set()
        filtered = []
        for item in state_queue:
            if item not in seen:
                seen.add(item)
                filtered.append(item)

        for state_name, state_url in filtered:
            print(f"\n--- PROCESSING: {state_name.upper()} ---")
            state_folder = os.path.join(BASE_ROOT, f"{state_name} v2")
            os.makedirs(state_folder, exist_ok=True)

            driver.get(state_url)
            wait_for_page(driver)

            county_links = driver.execute_script("""
                return Array.from(document.querySelectorAll('a'))
                    .map(a => (a.href || '').trim())
                    .filter(h => h.includes('/pins/') && !h.includes('toggle') && !h.includes('favorite'));
            """)
            county_links = list(dict.fromkeys(county_links))

            rows = []
            for idx, county_url in enumerate(county_links, start=1):
                try:
                    print(f"[{idx}/{len(county_links)}] Scraping {county_url}")
                    row = scrape_county(driver, state_name, county_url, today_str)
                    rows.append(row)
                except Exception as e:
                    print(f"[WARN] Failed county URL: {county_url}")
                    print(f"       {e}")
                    traceback.print_exc()

                # save every county so no data is lost
                save_checkpoint(rows, state_folder, state_name, today_str)

            print(f"✓ {state_name}: {len(rows)} county rows saved")

    finally:
        driver.quit()


if __name__ == "__main__":
    run_full_data_scrape()
```

## Extra improvements you should consider

1. **Store multi-link fields as arrays first** then flatten for Excel.
2. **Capture raw HTML snapshot** for failed counties so you can debug selector drift.
3. **Add retry wrapper** (1-2 retries) for intermittent page load issues.
4. **Log completeness score** per county (e.g., number of non-N/A fields) so you can quickly find poor parses.
5. **Use headless=False while developing** and only switch to headless in production.
