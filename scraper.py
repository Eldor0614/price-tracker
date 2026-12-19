import os
import time
from datetime import datetime, timezone

from selenium import webdriver
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

from storage import append_history, export_excel, export_json, load_history

INSTRUMENTS = [
    {"name": "Aluminium", "currency": "USD",
     "url": "https://www.investing.com/commodities/aluminum"},
    {"name": "PVC (DPVc1)", "currency": "CNY",
     "url": "https://www.investing.com/commodities/pvc-com-futures"},
]

HEADER = '[data-test="instrument-header-details"]'
FIELDS = {
    "price": "instrument-price-last",
    "change": "instrument-price-change",
    "change_pct": "instrument-price-change-percent",
    "market_state": "trading-state-label",
    "market_time": "trading-time-label",
}

NUMERIC_FIELDS = {"price", "change", "change_pct"}
PAUSE_SECONDS = 5


def to_number(text):
    if not text:
        return None
    cleaned = (
        text.replace(",", "")
        .replace("(", "")
        .replace(")", "")
        .replace("%", "")
        .replace("\u2212", "-")
        .strip()
    )
    try:
        return float(cleaned)
    except ValueError:
        return None


def build_driver():
    options = webdriver.ChromeOptions()
    options.page_load_strategy = "eager"
    if os.getenv("HEADLESS") == "1":
        options.add_argument("--headless=new")
        options.add_argument("--no-sandbox")
        options.add_argument("--disable-dev-shm-usage")
        options.add_argument("--window-size=1366,900")
    return webdriver.Chrome(options=options)


def read_field(driver, data_test):
    elements = driver.find_elements(By.CSS_SELECTOR, f'{HEADER} [data-test="{data_test}"]')
    return elements[0].text.strip() if elements else None


def scrape_instrument(driver, instrument):
    driver.get(instrument["url"])
    try:
        WebDriverWait(driver, 30).until(
            EC.visibility_of_element_located(
                (By.CSS_SELECTOR, f'{HEADER} [data-test="{FIELDS["price"]}"]')
            )
        )
    except TimeoutException:
        if "just a moment" in driver.title.lower():
            raise RuntimeError("Blocked by Cloudflare bot check")
        raise
    row = {"name": instrument["name"], "currency": instrument["currency"]}
    for key, data_test in FIELDS.items():
        value = read_field(driver, data_test)
        row[key] = to_number(value) if key in NUMERIC_FIELDS else value
    row["fetched_at_utc"] = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S")
    return row


def main():
    driver = build_driver()
    rows = []
    try:
        for index, instrument in enumerate(INSTRUMENTS):
            if index > 0:
                time.sleep(PAUSE_SECONDS)
            try:
                row = scrape_instrument(driver, instrument)
            except Exception as error:
                print(f"ERROR {instrument['name']}: {error}")
                continue
            print(row)
            rows.append(row)
    finally:
        driver.quit()

    if not rows:
        raise SystemExit("No data scraped")

    append_history(rows)
    history = load_history()
    export_excel(history)
    export_json(history)
    print(f"Saved {len(rows)} rows")


if __name__ == "__main__":
    main()