"""
scraper.py — Fetches Amazon prices for 4 Indian cities using saved login session.
Run login_and_fetch.py ONCE first to create amazon_session.json.

Usage:
  python scraper.py           — fetch live prices
  python scraper.py --test    — write mock prices to verify Excel
  python scraper.py --relogin — force re-login (if session expired)
"""
import asyncio
import json
import re
import random
import logging
import sys
from datetime import date, datetime
from pathlib import Path
from playwright.async_api import async_playwright
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment

EXCEL_FILE   = Path(__file__).parent / "Price_Tracker.xlsx"
SESSION_FILE = Path(__file__).parent / "amazon_session.json"
LOG_DIR      = Path(__file__).parent / "logs"
CONCURRENCY  = 3   # parallel pages per city

CITIES = [
    ("Mumbai",    "400077", "MUM"),
    ("Bengaluru", "560048", "BLR"),
    ("Delhi",     "110076", "DEL"),
    ("Kolkata",   "700019", "KOL"),
]

PRODUCTS = [
    # (brand, capacity, model, category, asin)
    # ── Existing SKUs ────────────────────────────────────────────────────────
    ("Haier",     "12 kg",          "HW120-DM14F9BKU1",                 "Washing Machine",      "B0FGTSGQCJ"),
    ("LG",        "12 kg",          "FHP1412Z5O",                        "Washing Machine",      "B0FDBBZWT6"),
    ("Samsung",   "12 kg",          "WW12DG5B24AXTL",                    "Washing Machine",      "B0DFD25CCX"),
    ("Bosch",     "10 kg",          "WGA254ZPIN",                        "Washing Machine",      "B0FPM1V872"),
    ("LG",        "9 kg",           "FHB1209Z2M",                        "Washing Machine",      "B0DHP2YF96"),
    ("LG",        "12 kg",          "T12SJMB1Z",                         "Washing Machine",      "B0DVRFB2CQ"),
    ("Voltas",    "11 kg",          "WTL1106UEAH",                       "Washing Machine",      "B0DCVYJ643"),
    ("Samsung",   "10 kg",          "WA80F10E2CTL",                      "Washing Machine",      "B0F2S2YTKP"),
    ("Samsung",   "9 kg",           "WA90BG4546BVTL",                    "Washing Machine",      "B0BR5CW7GN"),
    ("Whirlpool", "9.5 kg",         "360 BW PRO-H",                      "Washing Machine",      "B07L46LF5V"),
    ("Voltas",    "9 kg",           "WTL9006UEAH",                       "Washing Machine",      "B0F2TF3XK7"),
    ("Haier",     "9 kg",           "HWM90-688S8",                       "Washing Machine",      "B0CV4CMS1X"),
    ("Blue Star", "1 Ton 3 Star",   "IE312PNU 3450W",                    "AC",                   "B0F2J56GZR"),
    ("Blue Star", "1.5 Ton 5 Star", "IE518ZNURS 5110W",                  "AC",                   "B0FT8HVP1D"),
    ("Blue Star", "2 Ton 3 Star",   "IC318YNUS 2025W",                   "AC",                   "B0BZNXBFNK"),
    ("LG",        "1 Ton 3 Star",   "AS-Q12CNXE 3340W",                  "AC",                   "B0GF1D11FK"),
    ("LG",        "1.5 Ton 5 Star", "US-Q19YNZE 5000W",                  "AC",                   "B0DRG7M72Z"),
    ("LG",        "2 Ton 3 Star",   "US-Q24ENXE 6300W",                  "AC",                   "B0DRG85QHB"),
    ("Daikin",    "1 Ton 3 Star",   "MTKL35XV16 3520W",                  "AC",                   "B0GPWXCGV1"),
    ("Daikin",    "1.5 Ton 5 Star", "MTKM50U 5280W",                     "AC",                   "B09R4RYCJ4"),
    ("Daikin",    "2 Ton 3 Star",   "FTKL71UV16 7100W",                  "AC",                   "B0BHYKCBBK"),
    ("Hitachi",   "1 Ton 3 Star",   "RAS-G312PCDIBS 3520W",              "AC",                   "B0GP6YCT2Z"),
    ("Hitachi",   "1.5 Ton 5 Star", "RAS-V518PCDIBT 5000W",              "AC",                   "B0GP6VJMVD"),
    ("Hitachi",   "2 Ton 3 Star",   "RAS-G322PCDIBS 6340W",              "AC",                   "B0GP6PGNZM"),
    ("Panasonic", "1 Ton 3 Star",   "CU-SU12AKY3W 3450W",                "AC",                   "B0DSVSXK7W"),
    ("Panasonic", "1.5 Ton 5 Star", "CU-NU18BKY5WX 5100W",               "AC",                   "B0GHR4W2DR"),
    ("Panasonic", "2 Ton 3 Star",   "CU-SU24BKY3W 6700W",                "AC",                   "B0GHQZBYW6"),
    ("Haier",     "1 Ton 3 Star",   "HSU13K-PYSS3BN 3520W",              "AC",                   "B0CXVDLSZR"),
    ("Haier",     "1.5 Ton 5 Star", "HSU18K-PYSS5BN 5000W",              "AC",                   "B0CXV55SLJ"),
    ("Haier",     "2 Ton 3 Star",   "HSU24E-TXS3BE 6700W",               "AC",                   "B0BSFQGLNV"),
    ("Godrej",    "1 Ton 3 Star",   "AC1T EI 12PINV3R32 3450W",          "AC",                   "B0DR2YG4FF"),
    ("Godrej",    "1.5 Ton 5 Star", "EI 18II5T WZS 4700W",               "AC",                   "B0DSVRQJHY"),
    ("Godrej",    "2 Ton 3 Star",   "AC 2T EI 24I3T 6100W",              "AC",                   "B0FG38QBZB"),
    ("Voltas",    "1 Ton 3 Star",   "123V Vectra Elegant 1120W",          "AC",                   "B0BQR2491B"),
    ("Voltas",    "1.5 Ton 5 Star", "185V Vectra CAR 4850W",              "AC",                   "B0CWVDN3HZ"),
    ("Voltas",    "2 Ton 3 Star",   "243V Vectra CAJ 5900W",              "AC",                   "B0CXDQL98H"),
    # ── New SKUs ─────────────────────────────────────────────────────────────
    ("Blue Star", "1.5 Ton 3 Star", "IC318YNUS 5050W",                   "AC",                   "B0BZNXBFNK"),
    ("LG",        "1.5 Ton 3 Star", "AS-Q18JNXE 4400W",                  "AC",                   "B0GF1JFPV8"),
    ("Daikin",    "1.5 Ton 3 Star", "ATKL50UV16VAF 5000W",               "AC",                   "B0G7GXMB2Z"),
    ("Hitachi",   "1.5 Ton 3 Star", "RAS.D318PCD2BS1",                   "AC",                   "B0GP71KXP5"),
    ("Panasonic", "1.5 Ton 3 Star", "CS/CU-SU18BKY3W",                   "AC",                   "B0GHQVNMKQ"),
    ("Haier",     "1.5 Ton 3 Star", "HSA17VP-R3NB-I 4800W",              "AC",                   "B0GQ9P81TF"),
    ("Godrej",    "1.5 Ton 3 Star", "AC1.5T EI 18P3T WZT 3S 4800W",      "AC",                   "B0DR327PJK"),
    ("Voltas",    "1.5 Ton 3 Star", "183INV VERTIS AI ZEST GOLD 5100W",   "AC",                   "B0GSZSLW6N"),
    ("Haier",     "8 kg",           "EFL80-IM12IBIEBK",                  "Washing Machine - FL",  "B0D17YX6ZX"),
    ("LG",        "8 kg",           "FHB1208Z4M",                        "Washing Machine - FL",  "B0DD45WVCM"),
    ("Samsung",   "8 kg",           "WW80T504DAX1TL",                    "Washing Machine - FL",  "B0CPJG92ZS"),
    ("Bosch",     "8 kg",           "WAJ2826BIN",                        "Washing Machine - FL",  "B0D47334T5"),
    ("Whirlpool", "8 kg",           "XS8014BYW52E",                      "Washing Machine - FL",  "B0CVX81468"),
    ("Haier",     "8 kg",           "ETL80-AES5",                        "Washing Machine - TL",  "B0DXV1R1R4"),
    ("Haier",     "8 kg",           "HSW80-678ES8",                      "Washing Machine - TL",  "B0BSN31KZW"),
    ("LG",        "8 kg",           "T80VBMB4Z",                         "Washing Machine - TL",  "B0DPHTSTYJ"),
    ("Samsung",   "8 kg",           "WA80BG4441BGTL",                    "Washing Machine - TL",  "B0B8NK5HTH"),
    ("Bosch",     "8 kg",           "WOE80AH0IN",                        "Washing Machine - TL",  "B0GCNFRRL8"),
    ("Whirlpool", "8 kg",           "GREY 10YMW",                        "Washing Machine - TL",  "B0DGLPJ1MB"),
    ("IFB",       "8 kg",           "SENATOR MBN 8012 CMS",              "Washing Machine - FL",  "B0DCNVBFCL"),
    ("IFB",       "8 kg",           "TL801MG1",                          "Washing Machine - TL",  "B0D8L9RCK7"),
    ("IFB",       "1 Ton 3 Star",   "CI133SL11RGM3 3350W",               "AC",                   "B0GSJV6XTF"),
    ("IFB",       "1.5 Ton 5 Star", "CI185SL22SGN1 4700W",               "AC",                   "B0DTHYWTF3"),
    ("IFB",       "2 Ton 3 Star",   "CI223GD32RGM3 6200W",               "AC",                   "B0GSJXQ557"),
    ("IFB",       "1.5 Ton 3 Star", "CI173SS22RGM1 4700W",               "AC",                   "B0DTJ1YLRR"),
]

# ── Logging ───────────────────────────────────────────────────────────────────
LOG_DIR.mkdir(exist_ok=True)
log_file = LOG_DIR / f"tracker_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log"
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(message)s",
    handlers=[logging.FileHandler(log_file, encoding="utf-8"),
              logging.StreamHandler(sys.stdout)]
)
log = logging.getLogger(__name__)

# ── URL builder ───────────────────────────────────────────────────────────────
def amazon_url(asin, model):
    if asin:
        return f"https://www.amazon.in/dp/{asin}"
    key = model.split()[0]
    return f"https://www.amazon.in/s?k=%22{key}%22&i=appliances"

# ── Price parser ──────────────────────────────────────────────────────────────
def parse_amazon(html):
    mrp = 0
    mop = 0

    # Check unavailability
    if 'primary-availability-message' in html:
        m = re.search(r'class="[^"]*primary-availability-message[^"]*">([^<]+)<', html)
        if m:
            msg = m.group(1).strip().lower()
            if 'currently unavailable' in msg or 'discontinued' in msg or "don't know when" in msg:
                return 0, 0, m.group(1).strip()

    # MRP — data-a-strike="true"
    m = re.search(r'data-a-strike="true"[^>]*>.*?₹([\d,]+)', html, re.DOTALL)
    if m:
        val = int(m.group(1).replace(",", ""))
        if 5000 <= val <= 500_000:
            mrp = val

    # MOP — reinventPricePriceToPayMargin > a-price-whole
    idx = html.find('reinventPricePriceToPayMargin')
    if idx != -1:
        block = html[idx: idx + 800]
        m = re.search(r'class="a-price-whole">([\d,]+)', block)
        if m:
            val = int(m.group(1).replace(",", ""))
            if 5000 <= val <= 500_000:
                mop = val

    if mrp > 0 and mop > 0 and mop > mrp:
        mrp, mop = mop, mrp
    if mrp == 0 and mop > 0:
        mrp = mop

    status = "ok" if (mrp or mop) else "not_found"
    return mrp, mop, status

# ── Set pincode on Amazon ─────────────────────────────────────────────────────
async def set_pincode(page, pincode, city):
    """Change delivery pincode on Amazon via the location picker."""
    try:
        await page.goto("https://www.amazon.in", wait_until="domcontentloaded", timeout=20000)
        await page.wait_for_timeout(1500)

        # Click the "Deliver to" / location button
        loc = page.locator("#nav-global-location-popover-link, #glow-ingress-block").first
        if await loc.count():
            await loc.click()
            await page.wait_for_timeout(1000)

            # Enter pincode
            pin_input = page.locator("input#GLUXZipUpdateInput, input[data-action='GLUXZipUpdateInput']").first
            if await pin_input.count():
                await pin_input.fill("")
                await pin_input.type(pincode, delay=80)
                await page.wait_for_timeout(500)

                # Click Apply
                apply = page.locator("input#GLUXZipUpdate, span#GLUXZipUpdate input").first
                if await apply.count():
                    await apply.click()
                    await page.wait_for_timeout(2000)

                    # Dismiss dialog with keyboard if it appears
                    await page.wait_for_timeout(1500)
                    await page.keyboard.press("Escape")
                    await page.wait_for_timeout(500)

        log.info(f"  Pincode set to {pincode} ({city})")
    except Exception as e:
        log.warning(f"  Could not set pincode {pincode}: {e}")

# ── Fetch all products for one city ──────────────────────────────────────────
async def fetch_city(context, city, pincode, code):
    page = await context.new_page()
    results = []

    log.info(f"\n{'─'*50}")
    log.info(f"City: {city} ({pincode})")
    log.info(f"{'─'*50}")

    # Set the pincode for this city
    await set_pincode(page, pincode, city)

    semaphore = asyncio.Semaphore(CONCURRENCY)

    async def fetch_one(brand, cap, model, cat, asin):
        async with semaphore:
            url = amazon_url(asin, model)
            try:
                await page.goto(url, wait_until="domcontentloaded", timeout=25000)
                await page.wait_for_timeout(random.uniform(800, 1500))
                html    = await page.content()
                mrp, mop, status = parse_amazon(html)

                if status not in ("ok", "not_found"):
                    log.info(f"  [{code}] {model[:28]:28s}  {status}")
                elif status == "ok":
                    log.info(f"  [{code}] {model[:28]:28s}  MRP={mrp:>8,}  MOP={mop:>8,}")
                else:
                    log.warning(f"  [{code}] {model[:28]:28s}  No price found")
                return mrp, mop, status
            except Exception as e:
                log.warning(f"  [{code}] {model[:28]:28s}  Error: {e}")
                return 0, 0, "error"

    # Fetch sequentially within a city to avoid detection
    for brand, cap, model, cat, asin in PRODUCTS:
        r = await fetch_one(brand, cap, model, cat, asin)
        results.append(r)
        await asyncio.sleep(random.uniform(0.5, 1.2))

    await page.close()
    return results

# ── Excel writer ──────────────────────────────────────────────────────────────
GOLD = "F0A500"; WHITE = "FFFFFF"; LIGHT_GREY = "F5F5F5"
MRP_HDR = 2; MRP_DATA = 3
N = len(PRODUCTS)
MOP_HDR_ROW = N + 5; MOP_DATA_ROW = N + 6

def xfill(c): return PatternFill("solid", fgColor=c)
def ctr():    return Alignment(horizontal="center", vertical="center")

def get_or_create_col(ws, today_str, hdr_row):
    for col in range(6, ws.max_column + 2):
        val = ws.cell(hdr_row, col).value
        if val == today_str:
            return col
        if val is None:
            c = ws.cell(hdr_row, col)
            c.value = today_str
            c.font  = Font(name="Arial", bold=True, size=8, color=WHITE)
            c.fill  = xfill(GOLD); c.alignment = ctr()
            return col
    return ws.max_column + 1

def write_cell(ws, row, col, val, status):
    c = ws.cell(row, col)
    if status not in ("ok", "not_found", "error"):
        c.value = "Unavailable"
        c.font  = Font(name="Arial", size=8, color="C0392B", bold=True)
        c.fill  = xfill("FADBD8")
    elif val and val > 0:
        c.value = val; c.number_format = "#,##0"
        c.font  = Font(name="Arial", size=9)
    else:
        c.value = "N/A"
        c.font  = Font(name="Arial", size=9, color="AAAAAA")
    c.alignment = ctr()

def write_to_excel(city_results, today):
    today_str = today.strftime("%d-%b")
    log.info(f"\nWriting to {EXCEL_FILE.name} ...")
    wb = load_workbook(EXCEL_FILE)

    for (city, pincode, code), results in zip(CITIES, city_results):
        sh = f"Amazon {city}"
        if sh not in wb.sheetnames:
            log.warning(f"Sheet '{sh}' missing — run setup.py first")
            continue
        ws  = wb[sh]
        col = get_or_create_col(ws, today_str, MRP_HDR)

        # Mirror header to MOP table
        c = ws.cell(MOP_HDR_ROW, col)
        c.value = today_str
        c.font  = Font(name="Arial", bold=True, size=8, color=WHITE)
        c.fill  = xfill(GOLD); c.alignment = ctr()

        for i, (mrp, mop, status) in enumerate(results):
            write_cell(ws, MRP_DATA + i,     col, mrp, status)
            write_cell(ws, MOP_DATA_ROW + i, col, mop, status)

        log.info(f"  {sh}: col {col} ({today_str})")

    # Price History
    ph = wb["Price History"]
    last = 2
    for row in range(ph.max_row, 2, -1):
        if ph.cell(row, 2).value:
            last = row; break
    next_row = last + 1

    for i, (brand, cap, model, cat, asin) in enumerate(PRODUCTS):
        rf = xfill(WHITE) if next_row % 2 == 0 else xfill(LIGHT_GREY)
        ph.cell(next_row, 2).value = brand
        ph.cell(next_row, 3).value = cap
        ph.cell(next_row, 4).value = model
        ph.cell(next_row, 5).value = today
        ph.cell(next_row, 5).number_format = "DD-MMM-YYYY"

        col = 6
        for (city, pincode, code), results in zip(CITIES, city_results):
            mrp, mop, status = results[i]
            for val in [mrp, mop]:
                c = ph.cell(next_row, col)
                if status not in ("ok", "not_found", "error"):
                    c.value = "Unavailable"
                    c.font  = Font(name="Arial", size=8, color="C0392B")
                elif val and val > 0:
                    c.value = val; c.number_format = "#,##0"
                    c.font  = Font(name="Arial", size=8)
                else:
                    c.value = "N/A"
                    c.font  = Font(name="Arial", size=8, color="AAAAAA")
                c.fill = rf; c.alignment = ctr()
                col += 1

        c = ph.cell(next_row, 14); c.value = asin
        c.font = Font(name="Arial", size=8, color="888888")
        c.fill = rf; c.alignment = ctr()
        for ci in range(2, 15):
            ph.cell(next_row, ci).fill = rf
        next_row += 1

    wb.save(EXCEL_FILE)
    log.info("Saved successfully.")

# ── Test mode ─────────────────────────────────────────────────────────────────
def run_test_mode():
    log.info("TEST MODE — writing mock prices")
    city_results = []
    for city, pincode, code in CITIES:
        results = []
        for brand, cap, model, cat, asin in PRODUCTS:
            base = 22000 if cat == "Washing Machine" else 35000
            j    = random.randint(-3000, 3000)
            mrp  = base + j
            mop  = int(mrp * random.uniform(0.75, 0.92))
            status = "Unavailable" if random.random() < 0.05 else "ok"
            results.append((mrp, mop, status))
        city_results.append(results)
    write_to_excel(city_results, date.today())
    log.info("TEST MODE done.")

# ── Main ──────────────────────────────────────────────────────────────────────
async def main():
    if not SESSION_FILE.exists():
        log.error("No session found. Run: python login_and_fetch.py first")
        sys.exit(1)

    today = date.today()
    log.info("=" * 65)
    log.info(f"Price Tracker  |  {today.strftime('%d-%b-%Y')}  |  {len(PRODUCTS)} products x {len(CITIES)} cities")
    log.info("=" * 65)

    async with async_playwright() as pw:
        browser = await pw.chromium.launch(headless=True)

        # Load saved session (cookies + localStorage)
        with open(SESSION_FILE) as f:
            storage = json.load(f)

        city_results = []
        for city, pincode, code in CITIES:
            # Each city gets its own fresh context with the saved session
            context = await browser.new_context(
                storage_state=storage,
                user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/123.0.0.0 Safari/537.36",
                viewport={"width": 1280, "height": 800},
                locale="en-IN",
            )
            results = await fetch_city(context, city, pincode, code)
            city_results.append(results)
            await context.close()

        await browser.close()

    write_to_excel(city_results, today)
    log.info(f"Log: {log_file}")

if __name__ == "__main__":
    if "--test" in sys.argv:
        run_test_mode()
    elif "--relogin" in sys.argv:
        if SESSION_FILE.exists():
            SESSION_FILE.unlink()
            log.info("Session cleared.")
        import subprocess
        subprocess.run([sys.executable, str(Path(__file__).parent / "login_and_fetch.py")])
    else:
        asyncio.run(main())
