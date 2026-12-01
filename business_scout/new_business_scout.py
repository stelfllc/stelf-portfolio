"""
new_business_scout.py  --  v2.1  (STELF prospecting engine)
===========================================================
WHAT THIS DOES (run weekly)
---------------------------
  1. Geocodes your home base ("Adrian, Missouri") via OpenStreetMap Nominatim.
  2. Queries the free/legal OpenStreetMap Overpass API for named businesses
     within a 50-mile radius. Retries patiently across 3 mirrors because
     heavy radius queries occasionally hit 504 gateway timeouts.
  3. Loads last week's ENCRYPTED snapshot (Fernet) of everything ever seen.
  4. Diffs: records already in the snapshot are skipped entirely.
  5. PROFILES each genuinely-new business and scores it against the STELF
     client profile (small-town enterprises needing digital tools / ops
     tech / growth strategy).
  6. Sorts each new business into:
        HOT    -> strong STELF prospect
        WARM   -> plausible prospect, thin data
        COLD   -> weak fit (kept in snapshot only, not exported)
        OUT    -> ruled out (non-commercial or national chain)
  7. Writes/appends TWO cumulative CSVs (updated weekly, readable in Excel):
        qualified_biz.csv  (HOT + WARM, newest rows at bottom)
        ruled_out_biz.csv   (OUT, with the reason it was ruled out)
     plus a dated weekly report of everything new.

NO API KEYS. Free data (OpenStreetMap, ODbL). Everything runs offline.

RUN MODES
---------
  --baseline : score EVERYTHING from scratch (use ONCE after upgrading to v2,
               or if the CSVs were lost). Plain run afterwards diffs weekly.
  (no flags) : normal weekly diff run.

Requires:  Python 3.12, package "cryptography"   ->  pip install cryptography
"""

import csv
import io
import json
import math
import re
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime
from pathlib import Path

from cryptography.fernet import Fernet, InvalidToken

# ==========================================================================
# SETTINGS
# ==========================================================================
BASE_DIR     = Path(r"C:\Python\STELF\business_scout")
KEY_FILE     = BASE_DIR / ".scout_key"          # encryption key (BACK THIS UP)
SNAPSHOT     = BASE_DIR / "snapshot.enc"        # encrypted master list (ALL)
QUALIFIED    = BASE_DIR / "qualified_biz.csv"   # cumulative HOT+WARM (plaintext)
RULED_OUT    = BASE_DIR / "ruled_out_biz.csv"   # cumulative OUT (plaintext)

HOME_PLACE   = "Adrian, Missouri"
RADIUS_MILES = 50
INCLUDE_AMENITY = True
USER_AGENT   = "STELF-NewBusinessScout/2.1 (local personal tool)"

# Server-side processing allowance. Heavy radius sweeps need headroom.
OVERPASS_SERVER_TIMEOUT = 900        # seconds Overpass may spend computing
ATTEMPTS_PER_ENDPOINT   = 3          # tries per mirror before moving on
RETRY_WAIT_SECONDS      = 45         # pause between attempts (be polite)

OVERPASS_ENDPOINTS = [
    "https://overpass-api.de/api/interpreter",
    "https://overpass.kumi.systems/api/interpreter",
    "https://overpass.private.coffee/api/interpreter",   # 3rd mirror
]

# Amenities that are never business prospects (infrastructure etc.)
SKIP_AMENITIES = {
    "parking", "parking_space", "bench", "toilets", "drinking_water",
    "waste_basket", "vending_machine", "atm", "telephone", "recycling",
    "shelter", "bicycle_parking", "fuel", "charging_station", "post_box",
    "public_bookcase", "grave_yard", "place_of_worship",
}

# --------------------------------------------------------------------------
# STELF CLIENT PROFILE RULES
# --------------------------------------------------------------------------
RULE_OUT_CATEGORIES = {
    # religion
    "place_of_worship", "church", "mosque", "synagogue",
    # public / civic
    "townhall", "public_building", "library", "fire_station", "police",
    "post_office", "courthouse", "prison", "community_centre", "social_centre",
    "public_bookcase", "grave_yard", "military", "government",
    "childcare", "kindergarten", "school", "college", "university",
    "language_school", "music_school", "driving_school", "prep_school",
    # utilities & transport infrastructure
    "water_utility", "electricity", "gas", "waste_transfer_station",
    "bus_station", "train_station", "ferry_terminal", "airport", "heliport",
    # pure infrastructure shops
    "farm", "greenhouse", "plant_nursery_hobby",
}
RULE_OUT_CATEGORY_PATTERNS = re.compile(
    r"^(place_of_worship|school|kindergarten|college|university|library|"
    r"fire_station|police|post_office|townhall|courthouse)$")

# National chains: they buy marketing at corporate HQ, not from a local LLC.
CHAIN_NAMES = {
    "dollar general", "dollar tree", "family dollar", "walgreens", "cvs",
    "walmart", "super walmart", "target", "aldi", "casey's", "caseys",
    "casey's general store", "quiktrip", "qt", "kwik trip", "speedway",
    "7-eleven", "circle k", "hammer's", "hammers", "sinclair", "phillips 66",
    "conoco", "shell", "chevron", "mobil", "bp", "exxon",
    "mcdonald's", "mcdonalds", "burger king", "wendy's", "wendys",
    "sonic", "subway", "taco bell", "kfc", "pizza hut", "domino's",
    "dominos", "little caesars", "papa john's", "dairy queen",
    "arbys", "arby's", "hardee's", "hardees", "carl's jr", "jack in the box",
    "chipotle", "five guys", "panera", "starbucks", "dunkin",
    "napa", "napa auto parts", "oreilly", "o'reilly", "autozone",
    "advance auto parts", "carquest", "bomgaars", "tractor supply",
    "menards", "home depot", "lowe's", "lowes", "sutherlands",
    "ace hardware", "true value", "do it best", "oreilly auto",
    "sport clips", "great clips", "supercuts", "regis", "sally beauty",
    "laundry world", "planet fitness", "anytime fitness", "curves",
    "gnc", "payless", "rack room shoes", "shoe carnival", "burlington",
    "ross dress for less", "tj maxx", "marshalls", "kohl's", "kohls",
    "jcpenney", "staples", "office depot", "officemax", "gamestop",
    "petco", "petsmart", "chewy", "cintas", "ups store",
    "metro pcs", "t-mobile", "verizon wireless", "at&t", "cricket wireless",
    "boost mobile", "straight talk", "us cellular", "tracfone",
    "advance america", "world finance", "one main financial",
    "sun loan", "security finance",
}

# Prime STELF targets: independent owner-operators.
PRIME_CATEGORIES = {
    "restaurant", "cafe", "coffee_shop", "fast_food", "deli", "bakery",
    "bar", "pub", "ice_cream", "confectionery", "bbq", "diner",
    "hairdresser", "beauty", "nails", "massage", "tattoo", "barber",
    "veterinary", "pet_grooming", "laundry", "dry_cleaning",
    "florist", "photography", "tailor", "funeral_directors",
    "car_repair", "tyres", "car_service",
    "paint", "builder", "carpenter", "plumber", "electrician", "hvac",
    "roofing", "landscaping", "gardening", "pest_control",
    "construction", "tools",
    "butcher", "greengrocer", "furniture", "antiques", "second_hand",
    "boutique", "gift", "toys", "sports", "outdoor", "bikes",
    "musical_instrument", "jewelry", "electronics_repair",
    "accountant", "lawyer", "estate_agent", "notary",
    "travel_agency", "physiotherapist", "chiropractor",
    "optician", "therapy", "counseling",
}
PRIME_CATEGORY_WORDS = [
    "restaurant", "cafe", "coffee", "bakery", "bar", "grill", "deli", "brew",
    "hair", "beauty", "nail", "salon", "massage", "tattoo", "barber",
    "vet", "pet", "groom", "florist", "photo", "tailor", "seamstress",
    "car_repair", "autorepair", "tire", "tyre", "mechanic", "body_shop",
    "builder", "carpent", "plumb", "electric", "hvac", "heat", "cool",
    "roof", "landscape", "lawn", "garden", "pest", "concrete", "paint",
    "hardwar", "lumber", "tool", "welding", "machine_shop",
    "butcher", "grocer", "market", "bodega", "furniture", "antique",
    "boutique", "apparel", "cloth", "gift", "jewel",
    "accountant", "bookkeep", "tax_preparation", "attorney", "lawyer",
    "insur", "real_estate", "realtor", "notary", "travel",
    "chiropract", "physio", "dental", "dentist", "optician", "optometrist",
    "clinic", "therapy", "counsel", "wellness", "spa",
]

WEAK_CATEGORIES = {
    "bank", "hospital", "car_dealer", "fuel", "hotel", "motel",
    "employment_agency", "coworking", "storage_rental", "pawnbroker",
    "casino", "lottery",
}

SCORING = {
    "prime_category": 40,
    "chain_penalty": -100,
    "rule_out_penalty": -100,
    "has_website": 15,
    "has_phone": 10,
    "has_email": 10,
    "local_radius_bonus_15mi": 10,
    "weak_category": -10,
}

# ==========================================================================
# HELPERS
# ==========================================================================

def ensure_dirs():
    BASE_DIR.mkdir(parents=True, exist_ok=True)


def geocode_home(place: str) -> tuple[float, float]:
    url = ("https://nominatim.openstreetmap.org/search?"
           + urllib.parse.urlencode({"q": place, "format": "json", "limit": 1}))
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    with urllib.request.urlopen(req, timeout=30) as resp:
        data = json.loads(resp.read().decode("utf-8"))
    if not data:
        raise RuntimeError(f"Could not geocode '{place}'.")
    lat, lon = float(data[0]["lat"]), float(data[0]["lon"])
    print(f"[1/6] Home base: {place} -> ({lat:.4f}, {lon:.4f})")
    return lat, lon


def haversine_miles(lat1, lon1, lat2, lon2) -> float:
    r = 3958.8
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dp = p2 - p1
    dl = math.radians(lon2 - lon1)
    a = math.sin(dp / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2) ** 2
    return 2 * r * math.asin(math.sqrt(a))


def get_fernet() -> Fernet:
    if KEY_FILE.exists():
        return Fernet(KEY_FILE.read_bytes())
    key = Fernet.generate_key()
    KEY_FILE.write_bytes(key)
    print(f"      New encryption key created at {KEY_FILE}")
    print(f"      WARNING: delete this file = old snapshots unreadable forever. BACK IT UP.")
    return Fernet(key)


def build_query(lat: float, lon: float, radius_m: int) -> str:
    blocks = [
        f'nwr["shop"]["name"](around:{radius_m},{lat},{lon});',
        f'nwr["office"]["name"](around:{radius_m},{lat},{lon});',
        f'nwr["craft"]["name"](around:{radius_m},{lat},{lon});',
        f'nwr["healthcare"]["name"](around:{radius_m},{lat},{lon});',
    ]
    if INCLUDE_AMENITY:
        blocks.append(f'nwr["amenity"]["name"](around:{radius_m},{lat},{lon});')
    return (f"[out:json][timeout:{OVERPASS_SERVER_TIMEOUT}];\n(\n  "
            + "\n  ".join(blocks) + "\n);\nout center tags;")


def fetch_businesses(lat: float, lon: float) -> list[dict]:
    """Pull businesses from Overpass. Patient retries: heavy radius queries
    sometimes 504 while the server is busy - waiting a minute usually works."""
    radius_m = int(RADIUS_MILES * 1609.34)
    q = build_query(lat, lon, radius_m)
    encoded = urllib.parse.urlencode({"data": q}).encode("utf-8")

    payload = None
    total_attempts = 0
    for endpoint in OVERPASS_ENDPOINTS:
        host = endpoint.split("//")[1].split("/")[0]
        for attempt in range(1, ATTEMPTS_PER_ENDPOINT + 1):
            total_attempts += 1
            print(f"[2/6] Querying Overpass ({host}, attempt {attempt}/"
                  f"{ATTEMPTS_PER_ENDPOINT}) ... radius {RADIUS_MILES} mi. "
                  f"Can take 1-3 minutes per attempt.")
            try:
                req = urllib.request.Request(
                    endpoint, data=encoded,
                    headers={"User-Agent": USER_AGENT,
                             "Content-Type": "application/x-www-form-urlencoded"})
                with urllib.request.urlopen(req, timeout=OVERPASS_SERVER_TIMEOUT + 60) as resp:
                    payload = json.loads(resp.read().decode("utf-8"))
                break                       # success -> leave attempt loop
            except urllib.error.HTTPError as exc:
                if exc.code in (504, 502, 429, 503):
                    print(f"      Server busy (HTTP {exc.code}). "
                          f"Waiting {RETRY_WAIT_SECONDS}s before retry...")
                else:
                    print(f"      HTTP error {exc.code} - trying next mirror...")
                    break                   # non-load error -> next mirror
                time.sleep(RETRY_WAIT_SECONDS)
            except Exception as exc:                       # noqa: BLE001
                print(f"      Connection problem ({exc}). "
                      f"Retrying in {RETRY_WAIT_SECONDS}s...")
                time.sleep(RETRY_WAIT_SECONDS)
        if payload is not None:
            break                           # got data -> leave mirror loop
        print(f"      Mirror {host} gave up; moving to the next one.")
    if payload is None:
        raise RuntimeError(
            f"All Overpass mirrors failed after {total_attempts} attempts.\n"
            "  The servers are probably slammed right now.\n"
            "  Wait 15-30 minutes and run again - your snapshot is safe.")

    records, seen = [], set()
    for el in payload.get("elements", []):
        tags = el.get("tags", {})
        name = (tags.get("name") or "").strip()
        if not name:
            continue
        amenity = tags.get("amenity", "")
        if amenity in SKIP_AMENITIES:
            continue
        la = el.get("lat") or el.get("center", {}).get("lat")
        lo = el.get("lon") or el.get("center", {}).get("lon")
        if la is None or lo is None:
            continue
        kind = (tags.get("shop") or tags.get("office") or tags.get("craft")
                or tags.get("healthcare") or amenity or "other")
        key = f"{el['type']}/{el['id']}"
        if key in seen:
            continue
        seen.add(key)
        records.append({
            "osm_key":  key,
            "name":     name,
            "category": kind,
            "phone":    tags.get("phone") or tags.get("contact:phone", ""),
            "website":  tags.get("website") or tags.get("contact:website", ""),
            "email":    tags.get("email") or tags.get("contact:email", ""),
            "addr":     " ".join(filter(None, [
                            tags.get("addr:housenumber", ""),
                            tags.get("addr:street", ""),
                            tags.get("addr:city", "")])),
            "lat":      la,
            "lon":      lo,
        })
    print(f"      Pulled {len(records)} named businesses.")
    return records


def load_snapshot(fernet: Fernet) -> dict[str, dict]:
    if not SNAPSHOT.exists():
        print("[3/6] No previous snapshot -> BASELINE run.")
        return {}
    try:
        raw = fernet.decrypt(SNAPSHOT.read_bytes())
        rows = list(csv.DictReader(io.StringIO(raw.decode("utf-8"))))
        print(f"[3/6] Loaded snapshot: {len(rows)} businesses known.")
        return {r["osm_key"]: r for r in rows}
    except InvalidToken:
        raise RuntimeError("Could NOT decrypt snapshot.enc - key mismatch. "
                           "Do not delete .scout_key!")


# --------------------------------------------------------------------------
# PROFILING & CLASSIFICATION (the STELF-fit brain)
# --------------------------------------------------------------------------

def _cat_matches_prime(category: str) -> bool:
    cat = category.lower()
    if cat in PRIME_CATEGORIES:
        return True
    return any(w in cat for w in PRIME_CATEGORY_WORDS)


def profile_and_score(rec: dict, home: tuple[float, float]) -> dict:
    name_l = rec["name"].lower()
    cat_l = rec["category"].lower()
    reasons: list[str] = []
    score = 0.0

    # --- hard rule-outs -----------------------------------------------------
    if cat_l in RULE_OUT_CATEGORIES or RULE_OUT_CATEGORY_PATTERNS.match(cat_l):
        score += SCORING["rule_out_penalty"]
        reasons.append("Non-commercial / civic / educational / religious")
    if cat_l.startswith("amenity") or cat_l.startswith("public"):
        score += SCORING["rule_out_penalty"]
        reasons.append("Public amenity")

    # --- national chain detection ------------------------------------------
    chain_hit = None
    for chain in CHAIN_NAMES:
        if chain in name_l:
            chain_hit = chain
            break
    if chain_hit is None:
        if re.search(r"\b(supercenter|corporate|franchise|of america|usa inc)\b", name_l):
            chain_hit = "corporate-pattern"
    if chain_hit:
        score += SCORING["chain_penalty"]
        reasons.append(f"National chain / brand: '{chain_hit}'")

    # --- fit scoring ---------------------------------------------------------
    if _cat_matches_prime(cat_l):
        score += SCORING["prime_category"]
        reasons.append("Prime STELF target category (owner-operated)")
    elif cat_l in WEAK_CATEGORIES:
        score += SCORING["weak_category"]
        reasons.append("Weak-fit category (big org / low need)")

    if rec.get("website"):
        score += SCORING["has_website"]
    else:
        reasons.append("No website found (digital gap = opportunity)")
    if rec.get("phone"):
        score += SCORING["has_phone"]
    if rec.get("email"):
        score += SCORING["has_email"]

    dist = haversine_miles(home[0], home[1], rec["lat"], rec["lon"])
    rec["distance_mi"] = round(dist, 1)
    if dist <= 15:
        score += SCORING["local_radius_bonus_15mi"]
        reasons.append("Within 15 miles (relationship zone)")

    # --- tier ----------------------------------------------------------------
    if score <= SCORING["chain_penalty"]:
        tier = "OUT"
    elif score >= 55:
        tier = "HOT"
    elif score >= 30:
        tier = "WARM"
    else:
        tier = "COLD"

    data_richness = sum(bool(rec.get(k)) for k in ("website", "phone", "email"))
    rec.update({
        "fit_score":    int(score),
        "fit_tier":     tier,
        "fit_reason":   "; ".join(reasons) if reasons else "General business, no strong signal",
        "profile":      (f"{rec['category']} | data:{data_richness}/3 "
                         f"(site={bool(rec.get('website'))}, tel={bool(rec.get('phone'))}, "
                         f"em={bool(rec.get('email'))}) | {dist:.1f} mi"),
    })
    return rec


# --------------------------------------------------------------------------
# STORAGE
# --------------------------------------------------------------------------

def append_rows(path: Path, rows: list[dict], fieldnames: list[str]):
    new_file = not path.exists()
    with path.open("a", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(fh, fieldnames=fieldnames, extrasaction="ignore")
        if new_file:
            writer.writeheader()
        for row in rows:
            writer.writerow({k: row.get(k, "") for k in fieldnames})


QUALIFIED_FIELDS = ["added", "fit_tier", "fit_score", "name", "category",
                    "distance_mi", "addr", "phone", "website", "email",
                    "profile", "fit_reason"]
RULED_OUT_FIELDS = ["added", "name", "category", "distance_mi", "addr",
                    "fit_reason", "osm_key"]


def save_snapshot(fernet: Fernet, all_records: dict[str, dict]):
    buf = io.StringIO()
    fieldnames = ["osm_key", "name", "category", "phone", "website", "email",
                  "addr", "lat", "lon", "distance_mi", "fit_score",
                  "fit_tier", "fit_reason", "profile"]
    writer = csv.DictWriter(buf, fieldnames=fieldnames, extrasaction="ignore")
    writer.writeheader()
    for rec in all_records.values():
        writer.writerow(rec)
    SNAPSHOT.write_bytes(fernet.encrypt(buf.getvalue().encode("utf-8")))


def write_weekly_report(new_rows: list[dict]) -> Path:
    stamp = datetime.now().strftime("%Y-%m-%d")
    report = BASE_DIR / f"weekly_new_{stamp}.csv"
    fields = ["fit_tier", "fit_score", "name", "category", "distance_mi",
              "addr", "phone", "website", "email", "profile", "fit_reason"]
    with report.open("w", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(fh, fieldnames=fields, extrasaction="ignore")
        writer.writeheader()
        for rec in sorted(new_rows, key=lambda r: (-r["fit_score"], r["distance_mi"])):
            writer.writerow({k: rec.get(k, "") for k in fields})
    return report


# --------------------------------------------------------------------------
# MAIN
# --------------------------------------------------------------------------

def main(baseline: bool = False):
    ensure_dirs()
    fernet = get_fernet()
    home = geocode_home(HOME_PLACE)

    pulled = fetch_businesses(*home)
    previous = load_snapshot(fernet)

    print("[4/6] Diffing against snapshot ...")
    if baseline:
        truly_new = pulled
    else:
        truly_new = [r for r in pulled if r["osm_key"] not in previous]
    print(f"      {len(truly_new)} business(es) not in snapshot.")

    print("[5/6] Profiling & scoring against the STELF client profile ...")
    scored = [profile_and_score(rec, home) for rec in truly_new]
    tiers: dict[str, list[dict]] = {"HOT": [], "WARM": [], "COLD": [], "OUT": []}
    for rec in scored:
        tiers[rec["fit_tier"]].append(rec)

    merged = dict(previous)
    stamp = datetime.now().strftime("%Y-%m-%d")
    for rec in scored:
        rec["added"] = stamp
        merged[rec["osm_key"]] = rec
    save_snapshot(fernet, merged)
    print(f"      Snapshot saved (encrypted): {SNAPSHOT} "
          f"({len(merged)} businesses total)")

    qualified_rows = tiers["HOT"] + tiers["WARM"]
    if qualified_rows:
        append_rows(QUALIFIED, qualified_rows, QUALIFIED_FIELDS)
    if tiers["OUT"]:
        append_rows(RULED_OUT, tiers["OUT"], RULED_OUT_FIELDS)

    report = write_weekly_report(scored)
    print(f"[6/6] Weekly report: {report}")
    if qualified_rows:
        print(f"      Qualified list updated (+{len(qualified_rows)}): {QUALIFIED}")
    if tiers["OUT"]:
        print(f"      Ruled-out list updated (+{len(tiers['OUT'])}): {RULED_OUT}")

    print(f"\n===== WEEKLY RESULT: {len(scored)} new | "
          f"HOT {len(tiers['HOT'])} | WARM {len(tiers['WARM'])} | "
          f"COLD {len(tiers['COLD'])} | OUT {len(tiers['OUT'])} =====")
    for rec in sorted(qualified_rows, key=lambda r: (-r["fit_score"], r["distance_mi"]))[:20]:
        print(f"  [{rec['fit_tier']:<4}] {rec['fit_score']:>4} | "
              f"{rec['name'][:30]:<30} | {rec['category'][:18]:<18} | "
              f"{rec['distance_mi']:>5} mi | {rec['phone'] or '-'}")
    if len(qualified_rows) > 20:
        print(f"  ... and {len(qualified_rows) - 20} more in {QUALIFIED.name}")


if __name__ == "__main__":
    main(baseline="--baseline" in sys.argv)
