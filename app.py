#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Price & Stock Monitor
=====================
- Checks a list of product pages (Amazon, eBay, or any online store)
- Sends a Telegram and/or Email alert when:
    * the price drops (compared to the previous check)
    * the price reaches or goes below your target_price
    * the product is back in stock
- Saves history to CSV, SQLite and an Excel (.xlsx) report with a chart per product

Install:
    pip install requests beautifulsoup4 lxml openpyxl
    (optional, only if you use Selenium) pip install selenium

Usage:
    python price_monitor_en.py # keeps running, checks every hour
    python price_monitor_en.py --once # a single check (for cron / Task Scheduler)
    python price_monitor_en.py --test # sends a test notification
    python price_monitor_en.py --export # only regenerates the Excel report from history
"""

import argparse
import csv
import html
import json
import logging
import os
import random
import re
import smtplib
import sqlite3
import time
from datetime import datetime
from email.message import EmailMessage
from pathlib import Path

import requests
from bs4 import BeautifulSoup

# ============================================================
# 1) CONFIGURATION (you can also set these as environment variables)
# ============================================================

# --- Telegram (leave empty if you don't use it) ---
# Create a bot with @BotFather, get your chat_id from @userinfobot
TELEGRAM_BOT_TOKEN = os.getenv("TELEGRAM_BOT_TOKEN", "")
TELEGRAM_CHAT_ID = os.getenv("TELEGRAM_CHAT_ID", "")

# --- Email (leave empty if you don't use it) ---
# For Gmail use an "App Password", not your normal password.
SMTP_HOST = os.getenv("SMTP_HOST", "smtp.gmail.com")
SMTP_PORT = int(os.getenv("SMTP_PORT", "465")) # 465 = SSL
SMTP_USER = os.getenv("SMTP_USER", "")
SMTP_PASSWORD = os.getenv("SMTP_PASSWORD", "")
EMAIL_TO = os.getenv("EMAIL_TO", "")

# --- General ---
CHECK_INTERVAL_SECONDS = 60 * 60 # every hour
HISTORY_CSV = Path("price_history.csv")
DB_FILE = Path("price_history.db") # SQLite
EXCEL_FILE = Path("price_report.xlsx") # report with charts (regenerated after every check)
STATE_FILE = Path("state.json")
REQUEST_TIMEOUT = 25
MAX_RETRIES = 3

# --- Product list ---
# Fields:
# url (required)
# name (name shown in alerts; optional)
# target_price (alert when price <= this value; optional)
# price_selector (custom CSS selector for the price; optional)
# stock_selector (CSS selector for the stock text; optional)
# use_selenium (True if the page loads the price with JavaScript; optional)
PRODUCTS = [
    {
        "name": "A Light in the Attic (Books)",
        "url": "https://books.toscrape.com/catalogue/a-light-in-the-attic_1000/index.html",
        "price_selector": "p.price_color",
        "stock_selector": "p.instock.availability",
    },
    {
        "name": "Bulbasaur (ScrapeMe)",
        "url": "https://scrapeme.live/shop/Bulbasaur/",
        "price_selector": "p.price",
        "stock_selector": "p.stock",
    },
]

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "en-US,en;q=0.9,sq;q=0.8",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
}

# Keywords are multilingual on purpose (English, Albanian, Italian, German, French, Spanish)
OUT_OF_STOCK_WORDS = [
    "out of stock", "currently unavailable", "sold out", "unavailable",
    "nuk ka në stok", "nuk është në stok", "nuk eshte ne stok", "i shitur",
    "non disponibile", "esaurito", "nicht verfügbar", "ausverkauft",
    "rupture de stock", "agotado",
]
IN_STOCK_WORDS = [
    "in stock", "add to cart", "buy it now", "në stok", "ne stok",
    "disponibile", "verfügbar", "en stock", "shto në shportë", "shto ne shporte",
]

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
log = logging.getLogger("monitor")


# ============================================================
# 2) HELPER FUNCTIONS
# ============================================================

def parse_price(text):
    """Returns a float from strings like '1.234,56 €', '$1,234.56', 'US $19.99'."""
    if not text:
        return None
    m = re.search(r"\d[\d.,\s\u00a0\u202f]*", str(text))
    if not m:
        return None
    s = re.sub(r"[\s\u00a0\u202f]", "", m.group(0)).rstrip(".,")
    if not s:
        return None

    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."): # 1.234,56
            s = s.replace(".", "").replace(",", ".")
        else: # 1,234.56
            s = s.replace(",", "")
    elif "," in s:
        parts = s.split(",")
        if len(parts) == 2 and len(parts[1]) in (1, 2): # 19,99
            s = s.replace(",", ".")
        else: # 1,234 / 1,234,567
            s = s.replace(",", "")
    elif "." in s:
        parts = s.split(".")
        if len(parts) > 2 or len(parts[-1]) == 3: # 1.234 / 1.234.567
            s = s.replace(".", "")
    try:
        return float(s)
    except ValueError:
        return None


def detect_currency(text):
    if not text:
        return ""
    for sym, code in (("€", "EUR"), ("$", "USD"), ("£", "GBP"), ("лв", "BGN"),
                      ("lekë", "ALL"), ("Lek", "ALL"), ("ALL", "ALL")):
        if sym in text:
            return code
    m = re.search(r"\b(EUR|USD|GBP|CHF|ALL|CAD|AUD)\b", text)
    return m.group(1) if m else ""


def guess_stock_from_text(text):
    """True / False / None based on keywords."""
    if not text:
        return None
    t = text.lower()
    if any(w in t for w in OUT_OF_STOCK_WORDS):
        return False
    if any(w in t for w in IN_STOCK_WORDS):
        return True
    return None


# ============================================================
# 3) FETCHING THE PAGE (Requests or Selenium)
# ============================================================

def fetch_requests(url):
    last_err = None
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            r = requests.get(url, headers=HEADERS, timeout=REQUEST_TIMEOUT)
            if r.status_code == 200:
                return r.text
            last_err = f"HTTP {r.status_code}"
        except requests.RequestException as e:
            last_err = str(e)
        time.sleep(2 * attempt + random.random())
    raise RuntimeError(f"Failed to fetch the page: {last_err}")


def fetch_selenium(url):
    """For pages that load the price with JavaScript."""
    from selenium import webdriver
    from selenium.webdriver.chrome.options import Options

    opts = Options()
    opts.add_argument("--headless=new")
    opts.add_argument("--no-sandbox")
    opts.add_argument("--disable-gpu")
    opts.add_argument("--window-size=1366,900")
    opts.add_argument(f"--user-agent={HEADERS['User-Agent']}")
    driver = webdriver.Chrome(options=opts) # Selenium 4.6+ manages the driver itself
    try:
        driver.set_page_load_timeout(60)
        driver.get(url)
        time.sleep(4) # give JavaScript time to load the price
        return driver.page_source
    finally:
        driver.quit()


# ============================================================
# 4) EXTRACTING PRICE AND STOCK
# ============================================================

def _walk_jsonld(node):
    """Finds Product objects inside JSON-LD."""
    if isinstance(node, list):
        for x in node:
            yield from _walk_jsonld(x)
    elif isinstance(node, dict):
        t = node.get("@type")
        types = t if isinstance(t, list) else [t]
        if "Product" in types:
            yield node
        for v in node.values():
            if isinstance(v, (list, dict)):
                yield from _walk_jsonld(v)


def extract_jsonld(soup):
    price = currency = None
    in_stock = None
    for tag in soup.find_all("script", type="application/ld+json"):
        try:
            data = json.loads(tag.string or tag.get_text() or "")
        except (json.JSONDecodeError, TypeError):
            continue
        for prod in _walk_jsonld(data):
            offers = prod.get("offers")
            offers = offers if isinstance(offers, list) else [offers]
            for off in offers:
                if not isinstance(off, dict):
                    continue
                p = parse_price(off.get("price") or off.get("lowPrice"))
                if p is not None and price is None:
                    price = p
                    currency = off.get("priceCurrency", "")
                av = str(off.get("availability", ""))
                if av and in_stock is None:
                    if "InStock" in av or "LimitedAvailability" in av:
                        in_stock = True
                    elif any(k in av for k in ("OutOfStock", "SoldOut", "Discontinued")):
                        in_stock = False
        if price is not None:
            break
    return price, currency, in_stock


def extract_meta(soup):
    for prop in ("product:price:amount", "og:price:amount", "twitter:data1"):
        tag = soup.find("meta", attrs={"property": prop}) or soup.find("meta", attrs={"name": prop})
        if tag and tag.get("content"):
            p = parse_price(tag["content"])
            if p is not None:
                cur_tag = (soup.find("meta", attrs={"property": "product:price:currency"})
                           or soup.find("meta", attrs={"property": "og:price:currency"}))
                return p, (cur_tag.get("content") if cur_tag else "")
    return None, ""


def first_text(soup, selectors):
    for sel in selectors:
        el = soup.select_one(sel)
        if el:
            txt = el.get_text(" ", strip=True)
            if txt:
                return txt
    return ""


def extract_amazon(soup):
    price_txt = first_text(soup, [
        "span.a-price span.a-offscreen",
        "#corePrice_feature_div span.a-offscreen",
        "#priceblock_ourprice", "#priceblock_dealprice",
        "#price_inside_buybox",
    ])
    avail = first_text(soup, ["#availability span", "#availability", "#outOfStock"])
    in_stock = guess_stock_from_text(avail)
    if in_stock is None and soup.select_one("#add-to-cart-button"):
        in_stock = True
    return parse_price(price_txt), detect_currency(price_txt), in_stock


def extract_ebay(soup):
    price_txt = first_text(soup, [
        "div.x-price-primary span.ux-textspans",
        "#prcIsum", "#mm-saleDscPrc", "span[itemprop='price']",
    ])
    avail = first_text(soup, ["#qtyAvailability", "div.x-quantity__availability"])
    in_stock = guess_stock_from_text(avail)
    if in_stock is None:
        if soup.select_one("#binBtn_btn, a[data-testid='x-bin-action'], #isCartBtn_btn"):
            in_stock = True
        elif "this listing has ended" in soup.get_text(" ").lower():
            in_stock = False
    return parse_price(price_txt), detect_currency(price_txt), in_stock


def extract_product(product):
    """Returns (price, currency, in_stock) for a product."""
    url = product["url"]
    html_text = fetch_selenium(url) if product.get("use_selenium") else fetch_requests(url)
    soup = BeautifulSoup(html_text, "lxml")

    low = html_text.lower()
    if "captcha" in low and ("robot" in low or "automated" in low):
        raise RuntimeError("The page is asking for a CAPTCHA (anti-bot block). Try use_selenium=True or a longer interval.")

    price = currency = None
    in_stock = None

    # 1) Custom selectors take priority
    if product.get("price_selector"):
        txt = first_text(soup, [product["price_selector"]])
        price, currency = parse_price(txt), detect_currency(txt)
    if product.get("stock_selector"):
        in_stock = guess_stock_from_text(first_text(soup, [product["stock_selector"]]))

    # 2) Site-specific logic
    host = re.sub(r"^https?://(www\.)?", "", url).split("/")[0].lower()
    if price is None or in_stock is None:
        if "amazon." in host:
            p, c, s = extract_amazon(soup)
        elif "ebay." in host:
            p, c, s = extract_ebay(soup)
        else:
            p, c, s = None, "", None
        price = price if price is not None else p
        currency = currency or c
        in_stock = in_stock if in_stock is not None else s

    # 3) Generic fallback: JSON-LD, then meta tags
    if price is None or in_stock is None:
        p, c, s = extract_jsonld(soup)
        price = price if price is not None else p
        currency = currency or c
        in_stock = in_stock if in_stock is not None else s
    if price is None:
        p, c = extract_meta(soup)
        price, currency = p, currency or c

    # 4) Last-resort fallback for stock: page text
    if in_stock is None:
        in_stock = guess_stock_from_text(soup.get_text(" ", strip=True)[:20000])
        if in_stock is None and price is not None:
            in_stock = True # it has a price, assume it's on sale

    return price, currency or "", in_stock


# ============================================================
# 5) NOTIFICATIONS
# ============================================================

def send_telegram(text):
    if not (TELEGRAM_BOT_TOKEN and TELEGRAM_CHAT_ID):
        return False
    try:
        r = requests.post(
            f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage",
            data={
                "chat_id": TELEGRAM_CHAT_ID,
                "text": text,
                "parse_mode": "HTML",
                "disable_web_page_preview": "false",
            },
            timeout=20,
        )
        if r.ok:
            return True
        log.error("Telegram error: %s", r.text)
    except requests.RequestException as e:
        log.error("Telegram failed: %s", e)
    return False


def send_email(subject, body_html, body_text):
    if not (SMTP_USER and SMTP_PASSWORD and EMAIL_TO):
        return False
    try:
        msg = EmailMessage()
        msg["Subject"] = subject
        msg["From"] = SMTP_USER
        msg["To"] = EMAIL_TO
        msg.set_content(body_text)
        msg.add_alternative(body_html, subtype="html")
        if SMTP_PORT == 465:
            with smtplib.SMTP_SSL(SMTP_HOST, SMTP_PORT, timeout=30) as s:
                s.login(SMTP_USER, SMTP_PASSWORD)
                s.send_message(msg)
        else:
            with smtplib.SMTP(SMTP_HOST, SMTP_PORT, timeout=30) as s:
                s.starttls()
                s.login(SMTP_USER, SMTP_PASSWORD)
                s.send_message(msg)
        return True
    except Exception as e: # noqa: BLE001
        log.error("Email failed: %s", e)
        return False


def notify(title, lines, url):
    """Sends the alert to every configured channel."""
    safe_title = html.escape(title)
    safe_lines = [html.escape(l) for l in lines]
    tg_text = f"<b>{safe_title}</b>\n" + "\n".join(safe_lines) + f"\n\n<a href=\"{html.escape(url)}\">Open product</a>"
    mail_html = (f"<h3>{safe_title}</h3><p>" + "<br>".join(safe_lines) +
                 f"</p><p><a href=\"{html.escape(url)}\">Open product</a></p>")
    mail_text = title + "\n" + "\n".join(lines) + f"\n\n{url}"

    sent_tg = send_telegram(tg_text)
    sent_mail = send_email(title, mail_html, mail_text)
    if not (sent_tg or sent_mail):
        log.warning("No notification channel is configured or working. Message: %s", title)


# ============================================================
# 6) STATE AND HISTORY
# ============================================================

def load_state():
    if STATE_FILE.exists():
        try:
            return json.loads(STATE_FILE.read_text(encoding="utf-8"))
        except json.JSONDecodeError:
            log.warning("state.json is corrupted, starting fresh.")
    return {}


def save_state(state):
    STATE_FILE.write_text(json.dumps(state, ensure_ascii=False, indent=2), encoding="utf-8")


def init_db():
    with sqlite3.connect(DB_FILE) as con:
        con.execute("""CREATE TABLE IF NOT EXISTS price_history (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            ts TEXT NOT NULL,
            product TEXT NOT NULL,
            price REAL,
            currency TEXT,
            in_stock TEXT,
            event TEXT,
            url TEXT
        )""")
        con.execute("CREATE INDEX IF NOT EXISTS idx_prod_ts ON price_history (product, ts)")


def record_history(ts, name, price, currency, stock_label, event, url):
    """Writes one row to the CSV file and to SQLite."""
    new_file = not HISTORY_CSV.exists()
    # utf-8-sig so Excel opens special characters correctly
    with HISTORY_CSV.open("a", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        if new_file:
            w.writerow(["Date", "Product", "Price", "Currency", "In stock", "Event", "URL"])
        w.writerow([ts, name, "" if price is None else f"{price:.2f}".replace(".", ","),
                    currency, stock_label, event, url])
    with sqlite3.connect(DB_FILE) as con:
        con.execute(
            "INSERT INTO price_history (ts, product, price, currency, in_stock, event, url) VALUES (?,?,?,?,?,?,?)",
            (ts, name, price, currency, stock_label, event, url),
        )


def export_excel():
    """Generates price_report.xlsx: Summary + History + Charts (one chart per product)."""
    try:
        from openpyxl import Workbook
        from openpyxl.chart import LineChart, Reference
        from openpyxl.styles import Alignment, Font, PatternFill
        from openpyxl.utils import get_column_letter
    except ImportError:
        log.warning("openpyxl is missing (pip install openpyxl) - Excel report skipped.")
        return
    if not DB_FILE.exists():
        log.warning("No history yet to export.")
        return

    with sqlite3.connect(DB_FILE) as con:
        rows = con.execute(
            "SELECT ts, product, price, currency, in_stock, event, url FROM price_history ORDER BY ts"
        ).fetchall()
    if not rows:
        return

    head_font = Font(bold=True, color="FFFFFF")
    head_fill = PatternFill("solid", fgColor="1F4E78")

    def style_header(ws, ncols):
        for c in range(1, ncols + 1):
            cell = ws.cell(row=1, column=c)
            cell.font, cell.fill = head_font, head_fill
            cell.alignment = Alignment(horizontal="center")
        ws.freeze_panes = "A2"

    wb = Workbook()

    # --- Summary ---
    ws_sum = wb.active
    ws_sum.title = "Summary"
    ws_sum.append(["Product", "First price", "Current price", "Minimum", "Maximum",
                   "Change %", "Currency", "In stock", "Last check", "URL"])
    by_prod = {}
    for ts, name, price, cur, stock, ev, url in rows:
        by_prod.setdefault(name, []).append((ts, price, cur, stock, url))
    for name, items in by_prod.items():
        prices = [i[1] for i in items if i[1] is not None]
        first = prices[0] if prices else None
        last = prices[-1] if prices else None
        chg = ((last - first) / first) if (first and last is not None) else None
        ws_sum.append([name, first, last, min(prices) if prices else None,
                       max(prices) if prices else None, chg,
                       next((i[2] for i in reversed(items) if i[2]), ""),
                       items[-1][3], items[-1][0], items[-1][4]])
    style_header(ws_sum, 10)
    for r in range(2, ws_sum.max_row + 1):
        for c in (2, 3, 4, 5):
            ws_sum.cell(row=r, column=c).number_format = "#,##0.00"
        ws_sum.cell(row=r, column=6).number_format = "0.0%"

    # --- History ---
    ws_hist = wb.create_sheet("History")
    ws_hist.append(["Date", "Product", "Price", "Currency", "In stock", "Event", "URL"])
    for r in rows:
        ws_hist.append(list(r))
    style_header(ws_hist, 7)
    for r in range(2, ws_hist.max_row + 1):
        ws_hist.cell(row=r, column=3).number_format = "#,##0.00"
    ws_hist.auto_filter.ref = ws_hist.dimensions

    # --- Charts: helper table + one chart per product ---
    ws_ch = wb.create_sheet("Charts")
    ws_ch.append(["Product", "Date", "Price"])
    style_header(ws_ch, 3)
    row_cursor = 2
    anchor_row = 2
    for name, items in by_prod.items():
        pts = [(i[0], i[1]) for i in items if i[1] is not None]
        if len(pts) < 2:
            continue # at least 2 points are needed for a line
        first_r = row_cursor
        for ts, price in pts:
            ws_ch.append([name, ts, price])
            row_cursor += 1
        last_r = row_cursor - 1
        ch = LineChart()
        ch.title = name[:60]
        ch.y_axis.title = "Price"
        ch.x_axis.title = "Date"
        ch.height, ch.width = 8, 18
        ch.add_data(Reference(ws_ch, min_col=3, min_row=first_r, max_row=last_r), titles_from_data=False)
        ch.set_categories(Reference(ws_ch, min_col=2, min_row=first_r, max_row=last_r))
        ch.legend = None
        ch.x_axis.delete = False
        ch.y_axis.delete = False
        ws_ch.add_chart(ch, f"E{anchor_row}")
        anchor_row += 17
    for ws in (ws_sum, ws_hist, ws_ch):
        for col in range(1, ws.max_column + 1):
            letter = get_column_letter(col)
            width = max((len(str(c.value)) for c in ws[letter] if c.value is not None), default=10)
            ws.column_dimensions[letter].width = min(max(width + 2, 12), 55)

    try:
        wb.save(EXCEL_FILE)
        log.info("Excel report updated: %s", EXCEL_FILE)
    except PermissionError:
        log.warning("Cannot save %s - close it if it's open in Excel.", EXCEL_FILE)


# ============================================================
# 7) MAIN LOGIC
# ============================================================

def fmt_price(p, cur):
    return f"{p:,.2f} {cur}".strip() if p is not None else "—"


def check_product(product, state):
    url = product["url"]
    name = product.get("name") or url
    target = product.get("target_price")
    prev = state.get(url, {})
    prev_price = prev.get("price")
    prev_stock = prev.get("in_stock")

    try:
        price, currency, in_stock = extract_product(product)
    except Exception as e: # noqa: BLE001
        log.error("[%s] Error: %s", name, e)
        record_history(datetime.now().strftime("%Y-%m-%d %H:%M:%S"), name, None, "", "", f"ERROR: {e}", url)
        return

    events = []

    if price is None:
        events.append("Price not found")
        log.warning("[%s] Price not found (check your selectors).", name)
    else:
        # Price drop
        if prev_price is not None and price < prev_price:
            pct = (prev_price - price) / prev_price * 100
            events.append(f"PRICE DROP -{pct:.1f}%")
            notify(
                f"📉 Price drop: {name}",
                [f"Before: {fmt_price(prev_price, currency)}",
                 f"Now: {fmt_price(price, currency)} (-{pct:.1f}%)"],
                url,
            )
        # Target price reached (alert only when crossing the threshold)
        if target is not None and price <= target and (prev_price is None or prev_price > target):
            events.append("TARGET REACHED")
            notify(
                f"🎯 Target price reached: {name}",
                [f"Current price: {fmt_price(price, currency)}",
                 f"Target: {fmt_price(target, currency)}"],
                url,
            )

    # Back in stock
    if in_stock is True and prev_stock is False:
        events.append("BACK IN STOCK")
        notify(
            f"✅ Back in stock: {name}",
            [f"Price: {fmt_price(price, currency)}"],
            url,
        )
    elif in_stock is False and prev_stock is True:
        events.append("OUT OF STOCK")

    stock_label = {True: "Yes", False: "No", None: "?"}[in_stock]
    log.info("[%s] price=%s | stock=%s | %s", name, fmt_price(price, currency), stock_label,
             ", ".join(events) or "no changes")

    record_history(
        datetime.now().strftime("%Y-%m-%d %H:%M:%S"), name, price, currency,
        stock_label, ", ".join(events) or "—", url,
    )

    # Save state (don't wipe the old price if it wasn't found this time)
    state[url] = {
        "name": name,
        "price": price if price is not None else prev_price,
        "currency": currency or prev.get("currency", ""),
        "in_stock": in_stock if in_stock is not None else prev_stock,
        "last_check": datetime.now().isoformat(timespec="seconds"),
    }
    save_state(state)


def run_cycle():
    init_db()
    state = load_state()
    log.info("=== Check started (%d products) ===", len(PRODUCTS))
    for product in PRODUCTS:
        check_product(product, state)
        time.sleep(random.uniform(3, 8)) # short pause between requests
    export_excel()
    log.info("=== Check finished ===")


def main():
    ap = argparse.ArgumentParser(description="Price and stock monitor")
    ap.add_argument("--once", action="store_true", help="Run a single check and exit")
    ap.add_argument("--export", action="store_true", help="Only regenerate the Excel report from history")
    ap.add_argument("--test", action="store_true", help="Send a test notification")
    args = ap.parse_args()

    if args.test:
        notify("🔔 Test: Price monitor is working", ["Notifications are configured correctly."],
               "https://example.com")
        return

    if args.export:
        init_db()
        export_excel()
        return

    if args.once:
        run_cycle()
        return

    log.info("Monitor started. Checking every %d minutes. Press Ctrl+C to stop.", CHECK_INTERVAL_SECONDS // 60)
    while True:
        try:
            run_cycle()
        except Exception as e: # noqa: BLE001
            log.exception("Unexpected error in cycle: %s", e)
        try:
            time.sleep(CHECK_INTERVAL_SECONDS)
        except KeyboardInterrupt:
            log.info("Stopped by user.")
            break


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        log.info("Stopped by user.")
