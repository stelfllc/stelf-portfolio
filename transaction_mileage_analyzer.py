"""
TRANSACTION MILEAGE ANALYZER  v1.2  (towns externalized)
=================================================================
Reads every bank/card statement PDF in Downloads, extracts merchant
transactions, maps each merchant to a town, chains same-day stops into
real trip routes from home, estimates UNSCHEDULED monthly mileage, pulls
out fuel spending (incl. the $50+ = truck fill-up rule), merges it with
the calendar mileage floor, and prints the FINAL vehicle cost table.

v1.2: All geographic/location data (town names, distances, merchant
overrides, fuel-merchant regexes) now loads at runtime from a JSON file:
  - towns_config.json   (REAL data -- gitignored, never published)
  - towns_sample.json   (generic twin -- public, so anyone can run it)
Loaded in that order; first one found wins. Keeps this script itself
fully geography-neutral and safe to publish.

Requires:  pip install pypdf
Outputs :  Downloads\\transaction_mileage_report.txt
           Downloads\\transaction_trips.csv   (paste-ready for LibreOffice Calc)
"""

import os, re, csv, glob, json
from collections import defaultdict
from datetime import datetime

try:
    from pypdf import PdfReader
except ImportError:
    raise SystemExit("pypdf not installed. Run:  pip install pypdf")

# ------------------------------------------------------------------
# CONFIG -- tweak these if needed
# ------------------------------------------------------------------
DOWNLOADS        = os.path.join(os.path.expanduser("~"), "Downloads")
OUT_REPORT       = os.path.join(DOWNLOADS, "transaction_mileage_report.txt")
OUT_CSV          = os.path.join(DOWNLOADS, "transaction_trips.csv")
GAS_PRICE        = 3.15   # $/gallon average -- set to your local pump price
FUEL_FILL_MIN    = 50.0   # $50+ at a gas merchant = truck fill-up
CALENDAR_FLOOR   = 185    # miles/month from calendar_mileage_report.py
TRUCK_MPG        = 12     # owned full-size pickup
CAR_MPG          = 26     # household car
FILE_PATTERNS    = ["*CHECKING_STATEMENT*.pdf", "*STMSSCM*.pdf", "*VISASTMT*.pdf"]

# ------------------------------------------------------------------
# TOWN / LOCATION DATA -- loaded from JSON at runtime
# ------------------------------------------------------------------

def load_towns_config():
    """Load towns_config.json (real data) or towns_sample.json (public demo).
    Returns a dict of compiled/appropriately-shaped structures."""
    here = os.path.dirname(os.path.abspath(__file__))
    loaded = None
    used = None
    for name in ("towns_config.json", "towns_sample.json"):
        path = os.path.join(here, name)
        if os.path.exists(path):
            with open(path, "r", encoding="utf-8-sig") as f:
                loaded = json.load(f)
            used = name
            break
    if loaded is None:
        raise SystemExit(
            "No towns config found. Put towns_config.json (real) or "
            "towns_sample.json (demo) next to this script.")

    cfg = {
        "source": used,
        "home_town": loaded["home_town"],
        "in_town_loop": float(loaded.get("in_town_loop_miles", 2.0)),
        # one-way road miles from home -- close approximations
        "dist_home": dict(loaded["dist_home"]),
        # inter-town one-way miles; keys normalized as sorted tuples
        "pairs": {tuple(sorted((p[0], p[1]))): float(p[2])
                  for p in loaded["pairs"]},
        # specific merchant overrides when town keyword is ambiguous
        "overrides": [(re.compile(pat, re.I), town)
                      for pat, town in loaded["overrides"]],
        # town keyword search pairs
        "town_keywords": [(kw, town) for kw, town in loaded["town_keywords"]],
        # fuel merchants (convenience-store chains count too)
        "fuel_re": re.compile(loaded["fuel_pattern"], re.I),
    }
    return cfg


CFG = load_towns_config()
HOME_TOWN   = CFG["home_town"]
IN_TOWN_LOOP = CFG["in_town_loop"]
DIST_HOME   = CFG["dist_home"]
PAIRS       = CFG["pairs"]
OVERRIDES   = CFG["overrides"]
TOWN_KEYWORDS = CFG["town_keywords"]
FUEL_RE     = CFG["fuel_re"]

# Lines matching these are NOT driving (online, bills, transfers, fees)
IGNORE = re.compile(
    r"(AMAZON|AMZN|WALMART\.COM|WALMART\+|PLAYSTATION|ROKU|PRIME VIDEO|"
    r"DISNEY PLUS|APPLE\.COM|PROTON\*?|T-?MOBILE|WIRELESS|CONEXON|DATACAMP|"
    r"MALWAREBYTES|WEBROOT|US TREAS|SERVICE FEE|EXPEDIA|DOORDASH|ROBLOX|"
    r"365 MARKET|ROBUY|SQUARESPACE|ATM|A T M|FEE|PAYMENT|PAYMENT RECEIVED|"
    r"TRANSFER|DEPOSIT|DIVIDEND|INTEREST|INVESTOR_A|FED_CU|FED_CU|"
    r"AUTO_LENDER|BROKERAGE_ACH|LENDER_X|AUTOPAY|PM T PROTECTION|REWARDS-|CREDIT ADJ|"
    r"LOCAL_BANK_1|LOCAL_BANK_2|LOCAL_BANK_3|ACCT000000|CY\d{5}|ACH |CHECK |"
    r"MICROSOFT|GOOGLE|NETFLIX|HULU|SPONSOR)", re.I)

LONG_TRIP_RE = re.compile(r"(LONG_TRIP_A|LONG_TRIP_B|LONG_TRIP_C)")

# ------------------------------------------------------------------
# HELPERS
# ------------------------------------------------------------------

def stmt_year_from_filename(fn):
    m = re.match(r"(\d{4})", os.path.basename(fn))
    return int(m.group(1)) if m else None


def find_amount(lines, idx):
    """First currency amount on this line or the next two lines."""
    amt_re = re.compile(r"\$?\s*(\d{1,4}[,.]\d{2})")
    for j in (idx, idx + 1, idx + 2):
        if j >= len(lines):
            break
        m = amt_re.search(lines[j])
        if m:
            v = float(m.group(1).replace(",", ""))
            if v > 0:
                return v
    return None


def find_date_token(line, default_year):
    # Visa style 07/22/26 ; CU style 07-22-25 ; checking style 10/13
    m = re.search(r"\b(\d{2})[-/](\d{2})(?:[-/](\d{2}))?\b", line)
    if m:
        mo, dy = int(m.group(1)), int(m.group(2))
        yr = default_year
        if m.group(3):
            yy = int(m.group(3))
            yr = 2000 + yy if yy < 50 else 1900 + yy
        if 1 <= mo <= 12 and 1 <= dy <= 31:
            return (yr, mo, dy)
    return None


def classify_town(line):
    for rx, town in OVERRIDES:
        if rx.search(line):
            return town
    for kw, town in TOWN_KEYWORDS:
        if re.search(kw, line, re.I):
            return town
    return None


def leg_miles(a, b):
    if a == b:
        return 0
    key = tuple(sorted((a, b)))
    if key in PAIRS:
        return PAIRS[key]
    return DIST_HOME.get(a, 0) + DIST_HOME.get(b, 0)  # via home


def day_route_miles(towns):
    """Nearest-neighbor route from home through distinct towns, back home."""
    out = [t for t in towns if t != HOME_TOWN]
    home_loop = IN_TOWN_LOOP if HOME_TOWN in towns else 0.0
    if not out:
        return home_loop
    remaining = sorted(out, key=lambda t: DIST_HOME.get(t, 999))
    route, cur = [], HOME_TOWN
    while remaining:
        nxt = min(remaining, key=lambda t: leg_miles(cur, t))
        route.append(nxt)
        remaining.remove(nxt)
        cur = nxt
    miles = sum(leg_miles(route[i], route[i + 1]) for i in range(len(route) - 1))
    miles += leg_miles(HOME_TOWN, route[0]) + leg_miles(route[-1], HOME_TOWN)
    return miles + home_loop


# ------------------------------------------------------------------
# PARSE ALL PDFs
# ------------------------------------------------------------------
files = []
for pat in FILE_PATTERNS:
    files.extend(glob.glob(os.path.join(DOWNLOADS, pat)))
files = sorted(set(files))
print(f"Towns config loaded from : {CFG['source']}")
print(f"Found {len(files)} statement PDFs in Downloads\n")

records = []   # (year, month, day, merchant_line, amount, town, is_fuel, src)
long_trips = []

for fn in files:
    yr = stmt_year_from_filename(fn)
    src = os.path.basename(fn)
    try:
        reader = PdfReader(fn)
        text = "\n".join((p.extract_text() or "") for p in reader.pages)
    except Exception as e:
        print(f"  [WARN] could not read {src}: {e}")
        continue
    lines = [re.sub(r"\s+", " ", ln).strip() for ln in text.splitlines()]
    n_before = len(records)
    for i, ln in enumerate(lines):
        if not ln or len(ln) < 12:
            continue
        if IGNORE.search(ln):
            continue
        if LONG_TRIP_RE.search(ln):
            long_trips.append(src + " :: " + ln[:90])
            continue
        town = classify_town(ln)
        if not town:
            continue
        d = find_date_token(ln, yr)
        amt = find_amount(lines, i)
        if d is None or amt is None:
            continue
        records.append({
            "date": d, "line": ln[:100], "amount": amt, "town": town,
            "fuel": bool(FUEL_RE.search(ln)), "src": src,
        })
    print(f"  [OK] {src:<45} +{len(records)-n_before} merchant txns")

print(f"\nTotal located transactions: {len(records)}")

# ------------------------------------------------------------------
# TRIP CHAINING (per day, distinct towns)
# ------------------------------------------------------------------
by_day = defaultdict(list)
for r in records:
    by_day[(r["date"][0], r["date"][1], r["date"][2])].append(r)

trips = []
for (y, m, d), rs in sorted(by_day.items()):
    towns = sorted({r["town"] for r in rs})
    miles = day_route_miles(towns)
    fuel_dollars = sum(r["amount"] for r in rs if r["fuel"])
    fills = sum(1 for r in rs if r["fuel"] and r["amount"] >= FUEL_FILL_MIN)
    trips.append({"ym": f"{y}-{m:02d}", "date": f"{y}-{m:02d}-{d:02d}",
                  "towns": "->".join(towns), "miles": miles,
                  "fuel$": fuel_dollars, "fills": fills})

# ------------------------------------------------------------------
# MONTHLY AGGREGATION
# ------------------------------------------------------------------
monthly_miles = defaultdict(float)
monthly_fuel  = defaultdict(float)
monthly_fills = defaultdict(int)
for t in trips:
    monthly_miles[t["ym"]] += t["miles"]
    monthly_fuel[t["ym"]]  += t["fuel$"]
    monthly_fills[t["ym"]] += t["fills"]

# use months with >= 8 located-transaction-days (decent coverage) for the average
day_counts = defaultdict(int)
for t in trips:
    day_counts[t["ym"]] += 1
good_months = {ym for ym in monthly_miles if day_counts[ym] >= 8}
avg_txn_miles = (sum(monthly_miles[ym] for ym in good_months) / len(good_months)) if good_months else 0.0

# fuel: truck fills vs small car top-offs / food contamination
fill_dollars = sum(r["amount"] for r in records if r["fuel"] and r["amount"] >= FUEL_FILL_MIN)
small_dollars = sum(r["amount"] for r in records if r["fuel"] and r["amount"] < FUEL_FILL_MIN)
months_span = len(set(r["date"][0] * 12 + r["date"][1] for r in records)) or 1
truck_gal_mo  = fill_dollars / months_span / GAS_PRICE
small_gal_mo  = small_dollars / months_span / GAS_PRICE
implied_truck_miles = truck_gal_mo * TRUCK_MPG
implied_car_miles   = small_gal_mo * CAR_MPG
implied_total = implied_truck_miles + implied_car_miles

# ------------------------------------------------------------------
# MERGE + FINAL NUMBERS
# ------------------------------------------------------------------
total_monthly = CALENDAR_FLOOR + avg_txn_miles
# cross-check blended estimate against fuel-implied miles
blended = round((total_monthly + implied_total) / 2)

def tier(mi):
    return "LOW (<600)" if mi < 600 else ("MODERATE (600-1400)" if mi < 1400 else "HEAVY (>1400)")

VEHICLES = [
    ("2026 Toyota RAV4 Hybrid LE/SE FWD", 43, 32500, 5),
    ("2026 Toyota RAV4 Hybrid LE/SE AWD", 42, 34500, 5),
    ("2026 Toyota RAV4 Hybrid XLE Prem", 43, 37550, 5),
    ("Toyota Camry Hybrid",               48, 33000, 5),
    ("Hyundai Elantra Hybrid",            49, 29000, 5),
    ("Honda CR-V Hybrid",                 37, 38000, 5),
    ("Kia Sorento Hybrid",               37, 40000, 6),
    ("Toyota Sienna Hybrid (van)",        36, 44000, 8),
    ("Owned full-size pickup (12 MPG)",   12,     0, 6),
]

lines_out = []
A = lines_out.append
A("=" * 72)
A("FINAL DRIVING PROFILE -- CALENDARS + TRANSACTIONS MERGED")
A("=" * 72)
A("")
A(f"Months with good transaction coverage : {sorted(good_months)}")
A(f"Avg unscheduled miles/month (txn)      : {avg_txn_miles:,.0f}")
A(f"Calendar miles/month (floor)            : {CALENDAR_FLOOR:,}")
A(f"TOTAL ESTIMATED MONTHLY MILES           : {total_monthly:,.0f}   [tier: {tier(total_monthly)}]")
A(f"Fuel-implied cross-check (blended est.) : {blended:,} miles/month")
A("")
A("-" * 72)
A("MONTHLY BREAKDOWN (all located statement months)")
A("-" * 72)
A(f"{'Month':<10}{'Days':>6}{'Est miles':>12}{'Fuel $':>10}{'$50+ fills':>12}")
for ym in sorted(monthly_miles):
    mark = "" if day_counts[ym] >= 8 else "  (partial coverage)"
    A(f"{ym:<10}{day_counts[ym]:>6}{monthly_miles[ym]:>12,.0f}"
      f"{monthly_fuel[ym]:>10,.0f}{monthly_fills[ym]:>12}{mark}")
A("")
A("-" * 72)
A("FUEL ANALYSIS (both vehicles combined)")
A("-" * 72)
A(f"Fill-up charges ${FUEL_FILL_MIN:.0f}+ (mostly the pickup): ${fill_dollars:,.0f} over {months_span} statement-months")
A(f"  -> ~{truck_gal_mo:,.0f} gal/mo -> ~{implied_truck_miles:,.0f} truck miles/mo @ {TRUCK_MPG} MPG")
A(f"Smaller fuel-station charges (car top-offs + convenience food mixed in): ${small_dollars:,.0f}")
A(f"  -> ~{small_gal_mo:,.0f} gal/mo -> ~{implied_car_miles:,.0f} car miles/mo @ {CAR_MPG} MPG")
A(f"CAUTION: convenience-store food charges inflate the small-charge bucket;")
A(f"the ${FUEL_FILL_MIN:.0f}+ fill-up count is the more reliable truck signal.")
A("")
A("-" * 72)
A(f"FINAL VEHICLE COST TABLE  @ {blended:,} miles/month, gas ${GAS_PRICE:.2f}/gal")
A("-" * 72)
A(f"{'Vehicle':<40}{'MPG':>5}{'Fuel/mo':>10}{'Fuel/yr':>10}{'Price':>12}")
for name, mpg, price, seats in VEHICLES:
    fm = blended / mpg * GAS_PRICE
    A(f"{name:<40}{mpg:>5}{fm:>9,.0f}$ {fm*12:>9,.0f}$ "
      f"{('owned' if price==0 else f'{price:,}'):>10}")
pickup_fm = blended / TRUCK_MPG * GAS_PRICE
rav4_fm = blended / 43 * GAS_PRICE
A("")
A(f"Pickup -> RAV4 Hybrid fuel savings : ${pickup_fm - rav4_fm:,.0f}/month, "
  f"${(pickup_fm - rav4_fm)*12:,.0f}/year")
A("")
A("LONG-DISTANCE TRIPS EXCLUDED FROM MONTHLY AVERAGE:")
for lt in long_trips[:20]:
    A("  " + lt)
A("")
A("ASSUMPTIONS / NOTES:")
A(f" - Town distances are road-mile approximations from the home town in {CFG['source']}")
A(f" - Fuel >= ${FUEL_FILL_MIN:.0f} at gas merchants counted as truck fill-ups")
A(f" - In-town {HOME_TOWN} errands counted as one {IN_TOWN_LOOP:.0f}-mile loop per day, not per merchant")
A(" - Convenience-store food charges under $50 add noise to the car-fuel bucket")
A(" - Online/bill payments excluded (Amazon, Walmart.com, Roku, insurance...)")

report = "\n".join(lines_out)
print("\n" + report)

with open(OUT_REPORT, "w", encoding="utf-8") as f:
    f.write(report)
with open(OUT_CSV, "w", newline="", encoding="utf-8-sig") as f:
    w = csv.writer(f)
    w.writerow(["date", "towns_visited", "route_miles_est", "fuel_$", "fills_$50+"])
    for t in trips:
        w.writerow([t["date"], t["towns"], round(t["miles"], 1),
                    round(t["fuel$"], 2), t["fills"]])

print(f"\nSaved: {OUT_REPORT}")
print(f"Saved: {OUT_CSV}  ({len(trips)} trip days -- paste-safe for LibreOffice Calc)")
