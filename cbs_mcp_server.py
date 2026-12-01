"""
STELF CBS Pick'em MCP Server v3.1 (patched)
Elo + Vegas + pool consensus + opponent profiling + season race + tier grading.

Commands (VS Code terminal, from this file's folder):
  python cbs_mcp_server.py health          # check pool page + cookie
  python cbs_mcp_server.py standings       # dump pool weekly standings
  python cbs_mcp_server.py predict 14      # ranked picks, Vegas + crowd adjusted
  python cbs_mcp_server.py commit 14       # lock in baseline picks
  python cbs_mcp_server.py check 14        # fresh model vs committed picks
  python cbs_mcp_server.py watch           # SMS: kickoffs within 60 min
  python cbs_mcp_server.py consensus 14    # pool voting % + fade alerts
  python cbs_mcp_server.py backfill 13     # scrape weeks 1-13, build pick_history.json
  python cbs_mcp_server.py profile         # opponent behavioral profiles
  python cbs_mcp_server.py race            # season standings race, YTD points
  python cbs_mcp_server.py grade 13        # season tier accuracy backtest
  python cbs_mcp_server.py report 14       # full weekly report
  (no arguments)                            # run as MCP server for Lumo Desktop
"""
import json
import os
import re
import sys
import time
from pathlib import Path

import httpx
from dotenv import load_dotenv
from mcp.server.fastmcp import FastMCP

load_dotenv()

PICKS = "https://picks.cbssports.com"
ESPN = "https://site.api.espn.com/apis/site/v2/sports/football/nfl"
SEASON = int(os.getenv("NFL_SEASON", "2026"))
DATA_DIR = Path(__file__).parent / "data"
DATA_DIR.mkdir(exist_ok=True)
MODEL_FILE = DATA_DIR / "model.json"
COMMITTED_FILE = DATA_DIR / "committed_picks.json"
ACCURACY_FILE = DATA_DIR / "accuracy.json"
HISTORY_FILE = DATA_DIR / "pick_history.json"
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36")

START_RATING = 1500.0
K_FACTOR = 24.0
ABBR_MAP = {"WSH": "WAS"}
# --------------------------------------------------------------- logging

import logging

LOG_DIR = Path(__file__).parent / "logs"
LOG_DIR.mkdir(exist_ok=True)
#_file = open(LOG_DIR / "pickem.log", "a", encoding="utf-8")

import logging as _lg
_lg.basicConfig(
    level=_lg.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
    handlers=[_lg.StreamHandler(sys.stdout), _lg.FileHandler(
        LOG_DIR / "pickem.log", encoding="utf-8")],
)
_log = _lg.getLogger("pickem")

mcp = FastMCP("stelf-cbs-pickem")

# --------------------------------------------------------------- credentials

def _pool_id():
    pid = os.getenv("CBS_POOL_ID", "").strip()
    if not pid or pid.upper().startswith("YOUR"):
        raise RuntimeError("Edit .env: CBS_POOL_ID is missing.")
    return pid

def _entry_id():
    return os.getenv("CBS_ENTRY_ID", "").strip()

def _cbs_client() -> httpx.Client:
    cookie = os.getenv("CBS_SESSION_COOKIE", "").strip()
    if not cookie or cookie.upper().startswith("PASTE"):
        raise RuntimeError("Edit .env: CBS_SESSION_COOKIE is missing.")
    return httpx.Client(
        base_url=PICKS,
        headers={
            "User-Agent": UA,
            "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
            "Accept-Language": "en-US,en;q=0.9",
            "Sec-Fetch-Dest": "document",
            "Sec-Fetch-Mode": "navigate",
            "Sec-Fetch-Site": "same-origin",
            "Upgrade-Insecure-Requests": "1",
            "Referer": PICKS + "/",
            "Cookie": cookie,
        },
        follow_redirects=True, timeout=30)

# --------------------------------------------------------------- ESPN NFL data

def _espn_games(season: int, week: int):
    f = DATA_DIR / f"espn_{season}_w{week}.json"
    if f.exists() and time.time() - f.stat().st_mtime < 3600:
        return json.loads(f.read_text(encoding="utf-8"))
    r = httpx.get(f"{ESPN}/scoreboard",
                  params={"season": season, "seasonType": 2, "week": week},
                  headers={"User-Agent": UA}, timeout=30)
    r.raise_for_status()
    data = r.json()
    games = []
    for ev in data.get("events", []):
        comp = ev["competitions"][0]
        teams = {}
        for c in comp.get("competitors", []):
            home_away = c.get("homeAway", "away")
            t = c.get("team", {})
            teams[home_away] = {
                "abbr": t.get("abbreviation", "?"),
                "name": t.get("displayName", "?"),
                "score": float(c.get("score", 0) or 0),
            }
        status = (comp.get("status") or {}).get("type", {})
        odds_list = comp.get("odds") or []
        odds = odds_list[0] if odds_list else {}
        games.append({
            "home": teams.get("home", {}).get("abbr", "?"),
            "away": teams.get("away", {}).get("abbr", "?"),
            "home_name": teams.get("home", {}).get("name", "?"),
            "away_name": teams.get("away", {}).get("name", "?"),
            "home_score": teams.get("home", {}).get("score", 0),
            "away_score": teams.get("away", {}).get("score", 0),
            "finished": status.get("completed", False),
            "detail": status.get("detail", ""),
            "state": status.get("state", "pre"),
            "kickoff": ev.get("date", ""),
            "vegas_line": odds.get("details", ""),
            "over_under": odds.get("overUnder", ""),
        })
    f.write_text(json.dumps(games, indent=2), encoding="utf-8")
    return games

def _vegas_favorite(g):
    s = (g.get("vegas_line") or "").upper()
    if not s:
        return None
    if g["home"] in s:
        return g["home"]
    if g["away"] in s:
        return g["away"]
    for side in ("home", "away"):
        last_word = g[f"{side}_name"].split()[-1].upper()
        if len(last_word) >= 4 and last_word in s:
            return g[side]
    return None

# --------------------------------------------------------------- Elo model

def _load_model():
    if MODEL_FILE.exists():
        return json.loads(MODEL_FILE.read_text(encoding="utf-8"))
    return {"ratings": {}, "trained_through_week": 0}

def _save_model(m):
    MODEL_FILE.write_text(json.dumps(m, indent=2), encoding="utf-8")

def _win_prob(ra, rb):
    return 1.0 / (1.0 + 10 ** ((rb - ra) / 400.0))

def train_through_week(week: int) -> str:
    model = _load_model()
    start = model.get("trained_through_week", 0) + 1
    trained = 0
    for wk in range(start, week + 1):
        for g in _espn_games(SEASON, wk):
            if not g["finished"]:
                continue
            r = model["ratings"]
            rh = r.setdefault(g["home"], START_RATING)
            ra = r.setdefault(g["away"], START_RATING)
            exp_h = _win_prob(rh, ra)
            actual = 1.0 if g["home_score"] > g["away_score"] else (
                0.0 if g["home_score"] < g["away_score"] else 0.5)
            r[g["home"]] = rh + K_FACTOR * (actual - exp_h)
            r[g["away"]] = ra + K_FACTOR * ((1 - actual) - (1 - exp_h))
            trained += 1
    model["trained_through_week"] = max(model.get("trained_through_week", 0), week)
    _save_model(model)
    return f"Trained through week {week} ({trained} new games)."

# --------------------------------------------------------------- pool pages

def _fetch_pool_page(path: str) -> str:
    c = _cbs_client()
    r = c.get(path)
    r.raise_for_status()
    return r.text

def _clean_html_rows(html: str):
    rows = []
    for tr in re.findall(r"<tr[^>]*>(.*?)</tr>", html, re.S | re.I):
        cells = [re.sub(r"<[^>]+>", "", td).strip()
                 for td in re.findall(r"<t[dh][^>]*>(.*?)</t[dh]>", tr, re.S | re.I)]
        cells = [c for c in cells if c]
        if cells:
            rows.append(cells)
    return rows

def pool_healthcheck() -> str:
    pid = _pool_id()
    eid = _entry_id()
    html = _fetch_pool_page(f"/football/pickem/pools/{pid}/?entryId={eid}")
    title = re.search(r"<title[^>]*>(.*?)</title>", html, re.S | re.I)
    t = title.group(1).strip() if title else "?"
    if "join" in t.lower():
        return "LOGGED OUT - cookie expired, redo the DevTools cookie capture step."
    return f"Pool page OK ({len(html)} bytes). Title: {t}"

def pool_weekly_standings() -> str:
    pid = _pool_id()
    eid = _entry_id()
    html = _fetch_pool_page(
        f"/football/pickem/pools/{pid}/standings/weekly?entryId={eid}")
    rows = _clean_html_rows(html)
    if not rows:
        return "Page loaded but no <table> rows found. Paste me a screenshot so I can tune the parser."
    out = [" | ".join(r) for r in rows[:40]]
    return "\n".join(out)

# --------------------------------------------------------------- predictions

def _tier_for(conf):
    if conf >= 0.65:
        return "LOCK"
    if conf >= 0.57:
        return "LEAN"
    return "COIN-FLIP"

def _model_pick(g, r):
    p_home = _win_prob(r.get(g["home"], START_RATING), r.get(g["away"], START_RATING))
    return (g["home"] if p_home >= 0.5 else g["away"]), max(p_home, 1 - p_home)

def predict_week(week: int) -> str:
    model = _load_model()
    if model.get("trained_through_week", 0) < week - 1:
        train_through_week(week - 1)
        model = _load_model()
    games = _espn_games(SEASON, week)
    if not games:
        return f"No games found for week {week} - check NFL_SEASON in .env."
    r = model["ratings"]
    hist = _load_history()
    votes = _pool_votes(week, games, hist)
    ranked = []
    for g in games:
        fav, conf = _model_pick(g, r)
        vf = _vegas_favorite(g)
        vegas_agree = (vf is None) or (vf == fav)
        tier = _tier_for(conf)
        if not vegas_agree:
            tier = {"LOCK": "LEAN", "LEAN": "COIN-FLIP"}.get(tier, tier)
        crowd_key = fav
        crowd_pct = votes.get(f"{g['away']}@{g['home']}", {}).get(crowd_key, 0)
        crowd_n = sum(votes.get(f"{g['away']}@{g['home']}", {}).values())
        crowd_share = crowd_pct / crowd_n if crowd_n else 0
        tag = ""
        if crowd_n >= 8:
            if crowd_share >= 0.70 and vegas_agree:
                tier = {"COIN-FLIP": "LEAN", "LEAN": "LOCK"}.get(tier, tier)
                tag = "  << crowd backs it"
            elif crowd_share <= 0.15 and tier == "COIN-FLIP":
                tag = "  << crowd against it"
        line_txt = g["vegas_line"] or "n/a"
        dog_name = g["away_name"] if fav == g["home"] else g["home_name"]
        ranked.append((conf if vegas_agree else conf - 0.02, conf, tier, fav,
                       fav_name, dog_name, line_txt, tag, g))
    ranked.sort(reverse=True, key=lambda x: x[0])
    lines = [f"NFL Week {week} picks - LOCK/LEAN/COIN-FLIP (Vegas + crowd adjusted):"]
    for _, conf, tier, fav, fav_name, dog_name, line_txt, tag, g in ranked:
        line = f"[{tier}] Take {fav} ({fav_name}) over {dog_name} - {conf:.0%} conf | Vegas: {line_txt}{tag}"
        if g["finished"]:
            line += f"  (final: {g['away']} {g['away_score']:.0f} @ {g['home']} {g['home_score']:.0f})"
        lines.append(line)
    return "\n".join(lines)

# --------------------------------------------------------------- committed picks

def _load_committed():
    if COMMITTED_FILE.exists():
        return json.loads(COMMITTED_FILE.read_text(encoding="utf-8"))
    return {}

def commit_picks(week: int) -> str:
    model = _load_model()
    if model.get("trained_through_week", 0) < week - 1:
        train_through_week(week - 1)
        model = _load_model()
    r = model["ratings"]
    picks = {}
    for g in _espn_games(SEASON, week):
        fav, _ = _model_pick(g, r)
        picks[f"{g['away']}@{g['home']}"] = fav
    committed = _load_committed()
    committed[str(week)] = {"season": SEASON, "picks": picks,
                            "committed_at": time.strftime("%Y-%m-%d %H:%M")}
    COMMITTED_FILE.write_text(json.dumps(committed, indent=2), encoding="utf-8")
    lines = [f"Committed {len(picks)} picks for week {week}:"]
    lines += [f"  {m}: {t}" for m, t in picks.items()]
    lines.append("")
    lines.append("If you deviated when entering picks on CBS, edit")
    lines.append("data/committed_picks.json to match what you ACTUALLY picked.")
    return "\n".join(lines)

def check_picks(week: int = None) -> str:
    committed = _load_committed()
    if not committed:
        return "No committed picks yet. Run: python cbs_mcp_server.py commit <week>"
    if week is None:
        week = max(int(k) for k in committed)
    if str(week) not in committed:
        return f"No committed picks for week {week}. Commit first."
    train_through_week(week)
    model = _load_model()
    r = model["ratings"]
    my_picks = committed[str(week)]["picks"]
    keeps, switches, locked = [], [], []
    for g in _espn_games(SEASON, week):
        key = f"{g['away']}@{g['home']}"
        mine = my_picks.get(key)
        if mine is None or g.get("state") in ("in", "post"):
            locked.append(f"  {key}: {'live' if g.get('state') == 'in' else 'final'} - no action")
            continue
        now_fav, conf = _model_pick(g, r)
        vf = _vegas_favorite(g)
        v_tag = "" if (vf is None or vf == now_fav) else " << Vegas disagrees"
        if now_fav == mine:
            keeps.append(f"[KEEP] {key}: {mine} ({conf:.0%}){v_tag}")
        else:
            switches.append(f"[SWITCH?] {key}: you have {mine}, model now says {now_fav} ({conf:.0%}){v_tag}")
    switches.sort(); keeps.sort()
    out = [f"=== WEEK {week} PICK CHECK ({time.strftime('%a %b %d')}) ==="]
    out.append("\n-- RECOMMENDED CHANGES --")
    out += switches if switches else ["  None. Ride your picks."]
    out.append("\n-- CONFIRMED KEEPS --")
    out += keeps if keeps else ["  None pending."]
    out.append("\n-- LIVE/FINAL (no action possible) --")
    out += locked if locked else ["  None."]
    return "\n".join(out)

# --------------------------------------------------------------- pick history / profiles

def _load_history():
    if HISTORY_FILE.exists():
        return json.loads(HISTORY_FILE.read_text(encoding="utf-8"))
    return {}

def _save_history(h):
    HISTORY_FILE.write_text(json.dumps(h, indent=2), encoding="utf-8")

def backfill_history(final_week: int) -> str:
    """Scrape every past week's standings page and archive each member's picks."""
    pid, eid = _pool_id(), _entry_id()
    games_by_week = {}
    hist = _load_history()
    scraped = 0
    for wk in range(1, final_week + 1):
        print(f"... archiving week {wk} ...", flush=True)
        try:
            games_by_week[wk] = _espn_games(SEASON, wk)
        except Exception:
            continue
        html = _fetch_pool_page(
            f"/football/pickem/pools/{pid}/standings/weekly?entryId={eid}&week={wk}")
        abbrs = set()
        for g in games_by_week.get(wk, []):
            abbrs.add(g["away"]); abbrs.add(g["home"])
        for row in _clean_html_rows(html):
            member = None
            for cell in row:
                if re.search(r"[A-Za-z]", cell) and not re.fullmatch(
                        r"[A-Z]{2,4}|FINAL[A-Z]{4,8}|\d{1,3}|-", cell):
                    member = cell
                    break
            if not member:
                continue
            picks = [c for c in row if re.fullmatch(r"[A-Z]{2,4}", c) and c in abbrs]
            if picks:
                hist.setdefault(member, {})[str(wk)] = picks
                scraped += 1
        time.sleep(1.5)
    _save_history(hist)
    return f"Backfilled {scraped} member-weeks across {len(hist)} members -> data/pick_history.json"

def _pool_votes(week, games, hist):
    """Count pool votes for this week from archived history (fast, no scraping)."""
    votes = {f"{g['away']}@{g['home']}": {} for g in games}
    for member, weeks in hist.items():
        picks = weeks.get(str(week))
        if not picks:
            continue
        for abbr in picks:
            for g in games:
                if abbr in (g["away"], g["home"]):
                    key = f"{g['away']}@{g['home']}"
                    votes[key][abbr] = votes[key].get(abbr, 0) + 1
                    break
    return votes
def _norm_member(name: str) -> str:
    return re.sub(r"^\d+(?:st|nd|rd|th)\s*", "", name).strip()

def _elo_snapshots(final_week: int):
    """Ratings BEFORE each week (hindsight-free), for chalk measurement."""
    ratings, snaps = {}, {}
    for wk in range(1, final_week + 1):
        snaps[wk] = dict(ratings)
        for g in _espn_games(SEASON, wk):
            if not g["finished"]:
                continue
            rh = ratings.get(g["home"], START_RATING)
            ra = ratings.get(g["away"], START_RATING)
            p = _win_prob(rh, ra)
            actual = 1.0 if g["home_score"] > g["away_score"] else (
                0.0 if g["home_score"] < g["away_score"] else 0.5)
            ratings[g["home"]] = rh + K_FACTOR * (actual - p)
            ratings[g["away"]] = ra + K_FACTOR * ((1 - actual) - (1 - p))
    return snaps

def member_profiles() -> str:
    """Behavioral profile for every pool member from archived pick history."""
    hist = _load_history()
    if not hist:
        return "No history yet. Run: python cbs_mcp_server.py backfill <week>"
    all_weeks = [int(w) for weeks in hist.values() for w in weeks]
    snaps = _elo_snapshots(max(all_weeks) if all_weeks else 1)
    games_cache = {}
    my_name = (os.getenv("CBS_MY_NAME") or "").lower()()
    profiles = []
    for member_raw, weeks in hist.items():
        member = _norm_member(member_raw)
        total, chalk, upsets = 0, 0, 0
        weekly_pts = []
        for wk_s, picks in weeks.items():
            wk = int(wk_s)
            if wk not in games_cache:
                try:
                    games_cache[wk] = _espn_games(SEASON, wk)
                except Exception:
                    games_cache[wk] = []
            correct = 0
            for abbr in picks:
                abbr = ABBR_MAP.get(abbr, abbr)
                for g in games_cache[wk]:
                    if abbr not in (g["away"], g["home"]):
                        continue
                    if g["finished"]:
                        if g["home_score"] != g["away_score"]:
                            winner = g["home"] if g["home_score"] > g["away_score"] else g["away"]
                            if winner == abbr:
                                correct += 1
                        rh = snaps.get(wk, {}).get(g["home"], START_RATING)
                        ra = snaps.get(wk, {}).get(g["away"], START_RATING)
                        elo_fav = g["home"] if rh >= ra else g["away"]
                        total += 1
                        if abbr == elo_fav:
                            chalk += 1
                        else:
                            upsets += 1
                    break
            weekly_pts.append(correct)
        n = len(weekly_pts)
        avg = sum(weekly_pts) / n if n else 0
        cr = chalk / total if total else 0
        ur = upsets / total if total else 0
        b = max(weekly_pts) if weekly_pts else 0
        w = min(weekly_pts) if weekly_pts else 0
        tag = "  << YOU" if member.lower().startswith(my_name[:6]) else ""
        profiles.append((sum(weekly_pts), member, n, avg, cr, ur, b, w, tag))
    profiles.sort(reverse=True)
    lines = ["=== OPPONENT PROFILES (from archived pick history) ===",
             "name | wks | avg correct/wk | chalk% | upset% | best-worst week | total"]
    for tot, m, nw, avg, cr, ur, b, w, tag in profiles:
        lines.append(f"{m[:24]:<24} {nw:>3} {avg:>6.1f} {cr:>6.0%} {ur:>6.0%} "
                     f"{b}-{w:>2} {tot:>4}{tag}")
    return "\n".join(lines)

# --------------------------------------------------------------- pool consensus / fade

def pool_consensus(week: int = None) -> str:
    committed = _load_committed()
    if week is None:
        week = max(int(k) for k in committed) if committed else None
    if week is None:
        return "No week context - run commit first or pass a week number."
    games = _espn_games(SEASON, week)
    if not games:
        return f"No games found for week {week}."
    hist = _load_history()
    votes = _pool_votes(week, games, hist)
    model = _load_model()
    r = model["ratings"]
    my_picks = committed.get(str(week), {}).get("picks", {})
    lines = [f"=== WEEK {week} POOL CONSENSUS (from archived ballots) ==="]
    for g in games:
        key = f"{g['away']}@{g['home']}"
        v = votes.get(key, {})
        a, h = v.get(g["away"], 0), v.get(g["home"], 0)
        tot = a + h
        if tot == 0:
            lines.append(f"{key}: no archived votes (run backfill to populate)")
            continue
        crowd = g["away"] if a >= h else g["home"]
        crowd_pct = max(a, h) / tot
        model_fav, _ = _model_pick(g, r)
        mine = my_picks.get(key, model_fav)
        note = ""
        if crowd_pct >= 0.65 and crowd != mine:
            note = f"  << FADE ALERT: {crowd_pct:.0%} on {crowd}, we ride {mine}"
        lines.append(f"{key}: {g['away']} {a} - {h} {g['home']} "
                     f"| crowd: {crowd} ({crowd_pct:.0%}) | ours: {mine}{note}")
    return "\n".join(lines)

# --------------------------------------------------------------- tier accuracy backtest

def grade_history(final_week: int = None) -> str:
    if final_week is None:
        committed = _load_committed()
        final_week = (max(int(k) for k in committed) - 1) if committed else 13
    stats = {"LOCK": [0, 0.0], "LEAN": [0, 0.0], "COIN-FLIP": [0, 0.0]}
    ratings = {}
    for wk in range(1, final_week + 1):
        for g in _espn_games(SEASON, wk):
            if not g["finished"]:
                continue
            rh = ratings.get(g["home"], START_RATING)
            ra = ratings.get(g["away"], START_RATING)
            p_home = _win_prob(rh, ra)
            fav = g["home"] if p_home >= 0.5 else g["away"]
            conf = max(p_home, 1 - p_home)
            tier = _tier_for(conf)
            if g["home_score"] == g["away_score"]:
                credit = 0.5
            else:
                winner = g["home"] if g["home_score"] > g["away_score"] else g["away"]
                credit = 1.0 if fav == winner else 0.0
            stats[tier][0] += 1
            stats[tier][1] += credit
            actual = 1.0 if g["home_score"] > g["away_score"] else (
                0.0 if g["home_score"] < g["away_score"] else 0.5)
            ratings[g["home"]] = rh + K_FACTOR * (actual - p_home)
            ratings[g["away"]] = ra + K_FACTOR * ((1 - actual) - (1 - p_home))
    ACCURACY_FILE.write_text(json.dumps(
        {"through_week": final_week, "stats": {k: {"n": v[0], "wins": v[1]}
                                               for k, v in stats.items()}},
        indent=2), encoding="utf-8")
    lines = [f"=== TIER ACCURACY BACKTEST, weeks 1-{final_week} ==="]
    tot_n, tot_w = 0, 0.0
    for tier in ("LOCK", "LEAN", "COIN-FLIP"):
        n, w = stats[tier]
        tot_n += n
        tot_w += w
        pct = (w / n * 100) if n else 0
        lines.append(f"{tier:<10} {int(w)}/{n} = {pct:.0f}%")
    lines.append(f"{'OVERALL':<10} {int(tot_w)}/{tot_n} = "
                 f"{(tot_w / tot_n * 100) if tot_n else 0:.0f}%")
    return "\n".join(lines)

# --------------------------------------------------------------- weekly report

def build_report(week: int) -> str:
    parts = []
    try:
        parts.append(grade_history(week - 1))
    except Exception as e:
        parts.append(f"(accuracy backtest unavailable: {e})")
    try:
        parts.append(predict_week(week))
    except Exception as e:
        parts.append(f"(prediction unavailable: {e})")
    try:
        parts.append(pool_consensus(week))
    except Exception as e:
        parts.append(f"(consensus unavailable: {e})")
    try:
        parts.append(season_race())
    except Exception as e:
        parts.append(f"(race unavailable: {e})")
    txt = "\n\n".join(parts)
    (DATA_DIR / f"report_wk{week}.txt").write_text(txt, encoding="utf-8")
    return txt

# --------------------------------------------------------------- game-day watcher

def watch() -> str:
    from datetime import datetime, timezone
    sms_target = os.getenv("SMS_TARGET", "").strip()
    committed = _load_committed()
    if not committed:
        return "NOTHING_TO_SEND"
    week = max(int(k) for k in committed)
    if not sms_target:
        return "NOTHING_TO_SEND"
    now = datetime.now(timezone.utc)
    groups = {}
    for g in _espn_games(SEASON, week):
        ko_raw = g.get("kickoff", "")
        try:
            ko = datetime.fromisoformat(ko_raw.replace("Z", "+00:00"))
        except ValueError:
            continue
        if g.get("state") in ("in", "post"):
            continue
        mins_left = (ko - now).total_seconds() / 60
        if 0 <= mins_left <= 60:
            groups.setdefault(ko, []).append(g)
    if not groups:
        return "NOTHING_TO_SEND"
    my_picks = committed[str(week)].get("picks", {})
    lines = []
    for ko in sorted(groups):
        local = ko.astimezone()
        lines.append(local.strftime("KICKOFF %I:%M %p:").lstrip("0"))
        for g in groups[ko]:
            key = f"{g['away']}@{g['home']}"
            lines.append(f"  {g['away']} @ {g['home']} -> take {my_picks.get(key, '?')}")
    msg = "\n".join(lines)
    return f"SEND_TO: {sms_target}\nSUBJECT: Pickem Wk{week}\nMSG:\n{msg}"

# --------------------------------------------------------------- MCP tools

@mcp.tool()
def pickem_healthcheck() -> str:
    """Verify the CBS pool page loads with your session cookie."""
    return pool_healthcheck()

@mcp.tool()
def pickem_standings() -> str:
    """Pull your pool's weekly standings table."""
    return pool_weekly_standings()

@mcp.tool()
def pickem_predict(week: int) -> str:
    """Ranked LOCK/LEAN/COIN-FLIP picks, Vegas + crowd adjusted, for a week."""
    return predict_week(week)

@mcp.tool()
def pickem_power_rankings() -> str:
    """Current Elo power ratings for all NFL teams."""
    r = _load_model()["ratings"]
    if not r:
        return "No ratings yet - run pickem_predict first (it auto-trains)."
    ranked = sorted(r.items(), key=lambda x: -x[1])
    return "\n".join(f"{i+1}. {t}: {v:.0f}" for i, (t, v) in enumerate(ranked))

@mcp.tool()
def pickem_commit(week: int) -> str:
    """Commit the model's picks for a week as your baseline (run Tuesdays)."""
    return commit_picks(week)

@mcp.tool()
def pickem_check(week: int = None) -> str:
    """Compare committed picks against the re-trained model; flag switches."""
    return check_picks(week)

@mcp.tool()
def pickem_consensus(week: int = None) -> str:
    """Show what % of your pool is taking each team; flag fade opportunities."""
    return pool_consensus(week)

@mcp.tool()
def pickem_backfill(final_week: int) -> str:
    """Scrape all past weeks and archive every member's picks."""
    return backfill_history(final_week)

@mcp.tool()
def pickem_profile() -> str:
    """Behavioral profiles for every pool member."""
    return member_profiles()

@mcp.tool()
def pickem_race() -> str:
    """Season points race from live standings."""
    return season_race()

@mcp.tool()
def pickem_grade(final_week: int = None) -> str:
    """Season-to-date accuracy of each confidence tier (LOCK/LEAN/COIN-FLIP)."""
    return grade_history(final_week)

@mcp.tool()
def pickem_report(week: int) -> str:
    """Full weekly report: accuracy + picks + consensus + race."""
    return build_report(week)

# --------------------------------------------------------------- entry point

if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1] == "health":
        print(pool_healthcheck())
    elif len(sys.argv) > 1 and sys.argv[1] == "standings":
        print(pool_weekly_standings())
    elif len(sys.argv) > 1 and sys.argv[1] == "fetchnfl":
        print(json.dumps(_espn_games(SEASON, 12)[:2], indent=2))
    elif len(sys.argv) > 2 and sys.argv[1] == "predict":
        print(predict_week(int(sys.argv[2])))
    elif len(sys.argv) > 2 and sys.argv[1] == "commit":
        print(commit_picks(int(sys.argv[2])))
    elif len(sys.argv) > 1 and sys.argv[1] == "check":
        print(check_picks(int(sys.argv[2])) if len(sys.argv) > 2 else check_picks())
    elif len(sys.argv) > 1 and sys.argv[1] == "consensus":
        print(pool_consensus(int(sys.argv[2])) if len(sys.argv) > 2
              else pool_consensus())
    elif len(sys.argv) > 2 and sys.argv[1] == "backfill":
        print(backfill_history(int(sys.argv[2])))
    elif len(sys.argv) > 1 and sys.argv[1] == "profile":
        print(member_profiles())
    elif len(sys.argv) > 1 and sys.argv[1] == "race":
        print(season_race())
    elif len(sys.argv) > 1 and sys.argv[1] == "grade":
        print(grade_history(int(sys.argv[2])) if len(sys.argv) > 2
              else grade_history())
    elif len(sys.argv) > 2 and sys.argv[1] == "report":
        print(build_report(int(sys.argv[2])))
    elif len(sys.argv) > 1 and sys.argv[1] == "watch":
        print(watch())
    else:
        mcp.run()
